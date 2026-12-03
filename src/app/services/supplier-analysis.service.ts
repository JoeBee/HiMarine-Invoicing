import { Injectable } from '@angular/core';
import { BehaviorSubject, Observable } from 'rxjs';
import * as XLSX from 'xlsx';
import { isValidCellReference } from '../utils/file.utils';

export interface SupplierAnalysisFileInfo {
    fileName: string;
    file: File | null;
    rowCount: number;
    topLeftCell: string;
    category: 'Invoice' | 'Supplier Quotations';
    discount: number;
    isBlank?: boolean;
}

export interface SupplierAnalysisFileSet {
    id: number;
    files: SupplierAnalysisFileInfo[];
}

export interface ExcelRowData {
    [key: string]: any;
}

export interface SupplierAnalysisData {
    invoiceData: ExcelRowData[];
    supplierQuotationData: ExcelRowData[][];
    invoiceHeaders: string[];
    supplierQuotationHeaders: string[][];
}

@Injectable({
    providedIn: 'root'
})
export class SupplierAnalysisService {
    private fileSetsSubject = new BehaviorSubject<SupplierAnalysisFileSet[]>([]);
    fileSets$: Observable<SupplierAnalysisFileSet[]> = this.fileSetsSubject.asObservable();

    setFileSets(fileSets: SupplierAnalysisFileSet[]): void {
        this.fileSetsSubject.next(fileSets);
    }

    getFileSets(): SupplierAnalysisFileSet[] {
        return this.fileSetsSubject.value;
    }

    updateFileSet(id: number, files: SupplierAnalysisFileInfo[]): void {
        const currentSets = this.getFileSets();
        const existingSetIndex = currentSets.findIndex(s => s.id === id);

        let newSets: SupplierAnalysisFileSet[];
        if (existingSetIndex !== -1) {
            newSets = [...currentSets];
            newSets[existingSetIndex] = { ...newSets[existingSetIndex], files };
        } else {
            newSets = [...currentSets, { id, files }];
        }

        this.fileSetsSubject.next(newSets);
    }

    removeFileSet(id: number): void {
        const currentSets = this.getFileSets();
        this.fileSetsSubject.next(currentSets.filter(s => s.id !== id));
    }

    async extractDataFromFile(fileInfo: SupplierAnalysisFileInfo): Promise<{ headers: string[]; rows: ExcelRowData[] }> {
        if (fileInfo.isBlank || !fileInfo.file) {
            const blankHeaders = ['Description', 'Price', 'Total'];
            const blankRows: ExcelRowData[] = [];
            for (let i = 0; i < fileInfo.rowCount; i++) {
                const blankRow: ExcelRowData = {};
                blankHeaders.forEach(header => (blankRow[header] = ''));
                blankRows.push(blankRow);
            }
            return { headers: blankHeaders, rows: blankRows };
        }

        const buffer = await fileInfo.file.arrayBuffer();
        const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        if (!worksheet) {
            return { headers: [], rows: [] };
        }

        const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:Z100');
        let topLeftCellRef: XLSX.CellAddress = { c: 0, r: 0 };
        if (isValidCellReference(fileInfo.topLeftCell)) {
            try {
                topLeftCellRef = XLSX.utils.decode_cell(fileInfo.topLeftCell.toUpperCase());
            } catch {
                topLeftCellRef = { c: 0, r: 0 };
            }
        }

        const headers: string[] = [];
        for (let col = range.s.c; col <= range.e.c; col++) {
            const headerCell = worksheet[XLSX.utils.encode_cell({ r: topLeftCellRef.r, c: col })];
            headers.push(headerCell && headerCell.v ? String(headerCell.v) : `Column ${col + 1}`);
        }

        const rows: ExcelRowData[] = [];
        for (let row = topLeftCellRef.r + 1; row <= range.e.r; row++) {
            let hasData = false;
            const rowData: ExcelRowData = {};

            for (let col = range.s.c; col <= range.e.c; col++) {
                const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
                const value = cell && cell.v !== null && cell.v !== undefined ? cell.v : '';

                if (value !== '' && String(value).trim() !== '') {
                    hasData = true;
                }

                const headerName = headers[col - range.s.c];
                let finalValue = value;

                const headerLower = headerName.toLowerCase().trim();
                const isPriceColumn = headerLower === 'price' || headerLower.includes('price');

                if (fileInfo.discount !== undefined && fileInfo.discount !== 0 && isPriceColumn) {
                    if (typeof value === 'number') {
                        finalValue = value * (1 - fileInfo.discount);
                    } else if (!Number.isNaN(Number(value)) && String(value).trim() !== '') {
                        finalValue = Number(value) * (1 - fileInfo.discount);
                    }
                }

                rowData[headerName] = finalValue;
            }

            if (hasData) {
                let qtyKey: string | undefined;
                let priceKey: string | undefined;
                let totalKey: string | undefined;

                for (const key of Object.keys(rowData)) {
                    const keyLower = key.toLowerCase().trim();
                    if (keyLower === 'qty' || keyLower === 'quantity') {
                        qtyKey = key;
                    } else if (keyLower === 'price' || keyLower.includes('price')) {
                        priceKey = key;
                    } else if (keyLower === 'total' || keyLower.includes('total')) {
                        totalKey = key;
                    }
                }

                if (qtyKey && priceKey && totalKey) {
                    const qty = Number(rowData[qtyKey]);
                    const price = Number(rowData[priceKey]);
                    if (!Number.isNaN(qty) && !Number.isNaN(price)) {
                        rowData[totalKey] = qty * price;
                    }
                }

                rows.push(rowData);
            } else {
                break;
            }
        }

        return { headers, rows };
    }
}
