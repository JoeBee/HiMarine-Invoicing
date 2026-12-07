import { Injectable } from '@angular/core';
import { BehaviorSubject, Observable } from 'rxjs';
import * as XLSX from 'xlsx';
import { isValidCellReference } from '../utils/file.utils';

export interface SupplierFileInfo {
    fileName: string;
    topLeftCell: string;
    descriptionColumn: string;
    priceColumn: string;
    unitColumn: string;
    remarksColumn: string;
    descriptionHeader: string;
    priceHeader: string;
    unitHeader: string;
    remarksHeader: string;
    rowCount: number;
    file: File;
    hasData?: boolean;
    category?: string;
}

export interface ProcessedDataRow {
    fileName: string;
    description: string;
    price: number;
    unit: string;
    remarks: string;
    count: number;
    included: boolean;
    category?: string;
    originalData?: unknown[];
    originalHeaders?: string[];
}

export interface ExcelItemData {
    pos: number;
    description: string;
    remark: string;
    unit: string;
    qty: number;
    price: number;
    total: number;
    tabName: string;
    currency: string;
}

export interface ExcelProcessedData {
    [tabName: string]: {
        recordsWithTotal: number;
        sumOfTotals: number;
        items: ExcelItemData[];
    };
}

type PriceDividerMap = Record<string, number>;

const DEFAULT_PRICE_DIVIDERS: PriceDividerMap = {
    Bonded: 0.9,
    Provisions: 0.9
};

const DESCRIPTION_KEYWORDS = [
    'description', 'descrption', 'product', 'item', 'name',
    'product description', 'product description (en)'
];
const PRICE_KEYWORDS = ['price', 'cost', 'unit aud', 'value', 'precio'];
const UNIT_EXACT_VALUES = new Set(['unit', 'units', 'uom', 'uoms', 'u.m.', 'um', 'u.o.m.', 'u m']);
const REMARKS_KEYWORDS = ['remark', 'comment', 'comentarios', 'presentation'];

@Injectable({
    providedIn: 'root'
})
export class DataService {
    private supplierFilesSubject = new BehaviorSubject<SupplierFileInfo[]>([]);
    private processedDataSubject = new BehaviorSubject<ProcessedDataRow[]>([]);
    private priceDividerSubject = new BehaviorSubject<PriceDividerMap>({ ...DEFAULT_PRICE_DIVIDERS });
    private separateFreshProvisionsSubject = new BehaviorSubject<boolean>(false);
    private excelDataSubject = new BehaviorSubject<ExcelProcessedData | null>(null);

    supplierFiles$: Observable<SupplierFileInfo[]> = this.supplierFilesSubject.asObservable();
    processedData$: Observable<ProcessedDataRow[]> = this.processedDataSubject.asObservable();
    priceDivider$: Observable<PriceDividerMap> = this.priceDividerSubject.asObservable();
    separateFreshProvisions$: Observable<boolean> = this.separateFreshProvisionsSubject.asObservable();
    excelData$: Observable<ExcelProcessedData | null> = this.excelDataSubject.asObservable();

    async addSupplierFiles(files: File[], category?: string): Promise<void> {
        const currentFiles = this.supplierFilesSubject.value;
        const newFileInfos: SupplierFileInfo[] = [];

        for (const file of files) {
            const fileInfo = await this.analyzeFile(file, undefined, category);
            newFileInfos.push(fileInfo);
        }

        this.supplierFilesSubject.next([...currentFiles, ...newFileInfos]);
    }

    private isCellNonEmpty(cell: XLSX.CellObject | undefined): boolean {
        return Boolean(cell && cell.v !== null && cell.v !== undefined && String(cell.v).trim() !== '');
    }

    private isPriceCellPresent(cell: XLSX.CellObject | undefined): boolean {
        return Boolean(cell && cell.v && String(cell.v).trim() !== '');
    }

    private getEffectiveDescriptionCell(
        worksheet: XLSX.WorkSheet,
        row: number,
        range: XLSX.Range,
        descColIndex: number,
        priceColIndex: number,
        unitColIndex: number,
        remarksColIndex: number
    ): XLSX.CellObject | undefined {
        const directCell = worksheet[XLSX.utils.encode_cell({ r: row, c: descColIndex })];
        if (this.isCellNonEmpty(directCell)) {
            return directCell;
        }

        const priceCell = priceColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: priceColIndex })] : undefined;
        const unitCell = unitColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: unitColIndex })] : undefined;
        const remarksCell = remarksColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: remarksColIndex })] : undefined;
        if (this.isPriceCellPresent(priceCell) || this.isCellNonEmpty(unitCell) || this.isCellNonEmpty(remarksCell)) {
            return undefined;
        }

        const merges = worksheet['!merges'];
        if (merges) {
            for (const merge of merges) {
                if (merge.s.r === row && merge.e.r === row && merge.s.c <= descColIndex && merge.e.c >= descColIndex) {
                    const mergeOrigin = worksheet[XLSX.utils.encode_cell({ r: merge.s.r, c: merge.s.c })];
                    if (this.isCellNonEmpty(mergeOrigin)) {
                        return mergeOrigin;
                    }
                }
            }
        }

        let candidate: XLSX.CellObject | undefined;
        for (let col = range.s.c; col <= range.e.c; col++) {
            const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
            if (!this.isCellNonEmpty(cell)) {
                continue;
            }
            if (col >= descColIndex || candidate) {
                return undefined;
            }
            candidate = cell;
        }

        if (candidate && /[a-zA-Z]/.test(String(candidate.v))) {
            return candidate;
        }

        return undefined;
    }

    private shouldStopAfterUnpricedRow(
        worksheet: XLSX.WorkSheet,
        row: number,
        range: XLSX.Range,
        descColIndex: number,
        priceColIndex: number,
        unitColIndex: number,
        remarksColIndex: number
    ): boolean {
        const nextRow = row + 1;
        if (nextRow > range.e.r) {
            return true;
        }

        const nextDesc = this.getEffectiveDescriptionCell(
            worksheet,
            nextRow,
            range,
            descColIndex,
            priceColIndex,
            unitColIndex,
            remarksColIndex
        );
        const nextPrice = this.isPriceCellPresent(worksheet[XLSX.utils.encode_cell({ r: nextRow, c: priceColIndex })]);
        if (nextDesc || nextPrice) {
            return false;
        }

        const rowAfterBlank = row + 2;
        if (rowAfterBlank <= range.e.r) {
            const afterBlankDesc = this.getEffectiveDescriptionCell(
                worksheet,
                rowAfterBlank,
                range,
                descColIndex,
                priceColIndex,
                unitColIndex,
                remarksColIndex
            );
            const afterBlankPrice = this.isPriceCellPresent(
                worksheet[XLSX.utils.encode_cell({ r: rowAfterBlank, c: priceColIndex })]
            );
            if (afterBlankDesc && afterBlankPrice) {
                return false;
            }
        }

        return true;
    }

    private detectHeaderColumns(
        worksheet: XLSX.WorkSheet,
        headerRow: number,
        range: XLSX.Range
    ): {
        descriptionColumn: string;
        priceColumn: string;
        unitColumn: string;
        remarksColumn: string;
        descriptionHeader: string;
        priceHeader: string;
        unitHeader: string;
        remarksHeader: string;
    } {
        let descriptionColumn = 'NOT FOUND';
        let priceColumn = 'NOT FOUND';
        let unitColumn = 'NOT FOUND';
        let remarksColumn = 'NOT FOUND';
        let descriptionHeader = 'NOT FOUND';
        let priceHeader = 'NOT FOUND';
        let unitHeader = 'NOT FOUND';
        let remarksHeader = 'NOT FOUND';

        for (let col = range.s.c; col <= range.e.c; col++) {
            const headerCell = worksheet[XLSX.utils.encode_cell({ r: headerRow, c: col })];
            if (!headerCell || !headerCell.v) {
                continue;
            }
            const headerText = String(headerCell.v);
            const headerValue = headerText.toLowerCase().trim();

            if (DESCRIPTION_KEYWORDS.some(kw => headerValue.includes(kw))) {
                descriptionColumn = XLSX.utils.encode_col(col);
                descriptionHeader = headerText;
            }
            if (headerValue.length < 25 && PRICE_KEYWORDS.some(kw => headerValue.includes(kw))) {
                priceColumn = XLSX.utils.encode_col(col);
                priceHeader = headerText;
            }
            if (UNIT_EXACT_VALUES.has(headerValue)) {
                unitColumn = XLSX.utils.encode_col(col);
                unitHeader = headerText;
            }
            if (REMARKS_KEYWORDS.some(kw => headerValue.includes(kw))) {
                remarksColumn = XLSX.utils.encode_col(col);
                remarksHeader = headerText;
            }
        }

        return {
            descriptionColumn,
            priceColumn,
            unitColumn,
            remarksColumn,
            descriptionHeader,
            priceHeader,
            unitHeader,
            remarksHeader
        };
    }

    private countDataRows(
        worksheet: XLSX.WorkSheet,
        headerRow: number,
        range: XLSX.Range,
        descriptionColumn: string,
        priceColumn: string,
        unitColumn: string,
        remarksColumn: string,
        fallbackAnyData: boolean
    ): number {
        let rowCount = 0;

        if (descriptionColumn !== 'NOT FOUND' && priceColumn !== 'NOT FOUND') {
            const descColIndex = XLSX.utils.decode_col(descriptionColumn);
            const priceColIndex = XLSX.utils.decode_col(priceColumn);
            const unitColIndex = unitColumn !== 'NOT FOUND' ? XLSX.utils.decode_col(unitColumn) : -1;
            const remarksColIndex = remarksColumn !== 'NOT FOUND' ? XLSX.utils.decode_col(remarksColumn) : -1;
            let consecutiveBlankDescriptions = 0;

            for (let dataRow = headerRow + 1; dataRow <= range.e.r; dataRow++) {
                const descCell = this.getEffectiveDescriptionCell(
                    worksheet,
                    dataRow,
                    range,
                    descColIndex,
                    priceColIndex,
                    unitColIndex,
                    remarksColIndex
                );
                const priceCell = worksheet[XLSX.utils.encode_cell({ r: dataRow, c: priceColIndex })];
                const hasDescription = Boolean(descCell);
                const hasPrice = this.isPriceCellPresent(priceCell);

                if (!hasDescription) {
                    consecutiveBlankDescriptions++;
                    if (consecutiveBlankDescriptions >= 3) {
                        break;
                    }
                    continue;
                }

                consecutiveBlankDescriptions = 0;

                if (!hasPrice && this.shouldStopAfterUnpricedRow(
                    worksheet,
                    dataRow,
                    range,
                    descColIndex,
                    priceColIndex,
                    unitColIndex,
                    remarksColIndex
                )) {
                    break;
                }

                rowCount++;
            }
            return rowCount;
        }

        if (!fallbackAnyData) {
            return 0;
        }

        let consecutiveBlankRows = 0;
        for (let dataRow = headerRow + 1; dataRow <= range.e.r; dataRow++) {
            let hasData = false;
            for (let col = range.s.c; col <= range.e.c; col++) {
                if (this.isCellNonEmpty(worksheet[XLSX.utils.encode_cell({ r: dataRow, c: col })])) {
                    hasData = true;
                    break;
                }
            }
            if (hasData) {
                rowCount++;
                consecutiveBlankRows = 0;
            } else {
                consecutiveBlankRows++;
                if (consecutiveBlankRows >= 3) {
                    break;
                }
            }
        }
        return rowCount;
    }

    private async analyzeFile(file: File, explicitTopLeftCell?: string, category?: string): Promise<SupplierFileInfo> {
        const fileName = file.name.replace(/\.[^/.]+$/, '');
        const fallbackInfo: SupplierFileInfo = {
            fileName,
            topLeftCell: explicitTopLeftCell || 'NOT FOUND',
            descriptionColumn: 'NOT FOUND',
            priceColumn: 'NOT FOUND',
            unitColumn: 'NOT FOUND',
            remarksColumn: 'NOT FOUND',
            descriptionHeader: 'NOT FOUND',
            priceHeader: 'NOT FOUND',
            unitHeader: 'NOT FOUND',
            remarksHeader: 'NOT FOUND',
            rowCount: 0,
            file,
            category
        };

        try {
            const buffer = await file.arrayBuffer();
            const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            if (!worksheet) {
                return fallbackInfo;
            }

            const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:Z100');
            let headerRow = -1;
            let topLeftCell = 'NOT FOUND';

            if (explicitTopLeftCell) {
                topLeftCell = explicitTopLeftCell;
                try {
                    headerRow = isValidCellReference(explicitTopLeftCell)
                        ? XLSX.utils.decode_cell(explicitTopLeftCell.toUpperCase()).r
                        : 0;
                } catch {
                    headerRow = 0;
                }
            } else {
                for (let row = range.s.r; row <= range.e.r && headerRow === -1; row++) {
                    for (let col = range.s.c; col <= range.e.c; col++) {
                        const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
                        if (!cell || !cell.v) {
                            continue;
                        }
                        const cellValue = String(cell.v).toLowerCase();
                        if (cellValue.length <= 25 && DESCRIPTION_KEYWORDS.some(kw => cellValue.includes(kw))) {
                            headerRow = row;
                            topLeftCell = XLSX.utils.encode_cell({ r: row, c: range.s.c });
                            break;
                        }
                    }
                }
            }

            if (headerRow === -1) {
                return fallbackInfo;
            }

            const detected = this.detectHeaderColumns(worksheet, headerRow, range);
            const rowCount = this.countDataRows(
                worksheet,
                headerRow,
                range,
                detected.descriptionColumn,
                detected.priceColumn,
                detected.unitColumn,
                detected.remarksColumn,
                Boolean(explicitTopLeftCell)
            );

            return {
                fileName,
                topLeftCell,
                ...detected,
                rowCount,
                file,
                category
            };
        } catch (error) {
            console.error(`Failed to analyze supplier file "${file.name}":`, error);
            return fallbackInfo;
        }
    }

    async processSupplierFiles(): Promise<void> {
        const supplierFiles = this.supplierFilesSubject.value;
        const allData: ProcessedDataRow[] = [];
        const updatedSupplierFiles: SupplierFileInfo[] = [];

        for (const fileInfo of supplierFiles) {
            const rowData = await this.extractDataFromFile(fileInfo);
            allData.push(...rowData);
            updatedSupplierFiles.push({
                ...fileInfo,
                hasData: rowData.length > 0
            });
        }

        this.supplierFilesSubject.next(updatedSupplierFiles);
        this.processedDataSubject.next(allData);
    }

    private async extractDataFromFile(fileInfo: SupplierFileInfo): Promise<ProcessedDataRow[]> {
        if (
            !isValidCellReference(fileInfo.topLeftCell) ||
            fileInfo.descriptionColumn === 'NOT FOUND'
        ) {
            return [];
        }

        try {
            const buffer = await fileInfo.file.arrayBuffer();
            const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            if (!worksheet) {
                return [];
            }

            const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:Z100');
            const topLeftCellRef = XLSX.utils.decode_cell(fileInfo.topLeftCell.toUpperCase());
            const descColIndex = XLSX.utils.decode_col(fileInfo.descriptionColumn);
            const priceColIndex = fileInfo.priceColumn !== 'NOT FOUND' ? XLSX.utils.decode_col(fileInfo.priceColumn) : -1;
            const unitColIndex = fileInfo.unitColumn !== 'NOT FOUND' ? XLSX.utils.decode_col(fileInfo.unitColumn) : -1;
            const remarksColIndex = fileInfo.remarksColumn !== 'NOT FOUND' ? XLSX.utils.decode_col(fileInfo.remarksColumn) : -1;

            const originalHeaders: string[] = [];
            for (let col = range.s.c; col <= range.e.c; col++) {
                const headerCell = worksheet[XLSX.utils.encode_cell({ r: topLeftCellRef.r, c: col })];
                originalHeaders.push(headerCell && headerCell.v ? String(headerCell.v) : '');
            }

            const rows: ProcessedDataRow[] = [];
            let consecutiveBlankDescriptions = 0;

            for (let row = topLeftCellRef.r + 1; row <= range.e.r; row++) {
                const descCell = this.getEffectiveDescriptionCell(
                    worksheet,
                    row,
                    range,
                    descColIndex,
                    priceColIndex,
                    unitColIndex,
                    remarksColIndex
                );
                const priceCell = priceColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: priceColIndex })] : undefined;
                const unitCell = unitColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: unitColIndex })] : undefined;
                const remarksCell = remarksColIndex >= 0 ? worksheet[XLSX.utils.encode_cell({ r: row, c: remarksColIndex })] : undefined;

                const hasDescription = Boolean(descCell);
                const hasPrice = this.isPriceCellPresent(priceCell);

                if (!hasDescription) {
                    consecutiveBlankDescriptions++;
                    if (consecutiveBlankDescriptions >= 3) {
                        break;
                    }
                    continue;
                }

                consecutiveBlankDescriptions = 0;

                if (!hasPrice && priceColIndex >= 0 && this.shouldStopAfterUnpricedRow(
                    worksheet,
                    row,
                    range,
                    descColIndex,
                    priceColIndex,
                    unitColIndex,
                    remarksColIndex
                )) {
                    break;
                }

                const originalRowData: unknown[] = [];
                for (let col = range.s.c; col <= range.e.c; col++) {
                    const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
                    originalRowData.push(cell && cell.v !== undefined && cell.v !== null ? cell.v : '');
                }

                let adjustedPrice = NaN;
                if (hasPrice && priceCell) {
                    const originalPrice = Number(priceCell.v);
                    const priceDivider = this.getPriceDividerForCategory(fileInfo.category);
                    const safeDivider = priceDivider > 0 ? priceDivider : 1;
                    adjustedPrice = originalPrice / safeDivider;
                }

                rows.push({
                    fileName: fileInfo.fileName,
                    description: String(descCell!.v).trim(),
                    price: adjustedPrice,
                    unit: unitCell && unitCell.v !== undefined && unitCell.v !== null ? String(unitCell.v).trim() : '',
                    remarks: remarksCell && remarksCell.v !== undefined && remarksCell.v !== null ? String(remarksCell.v).trim() : '',
                    count: 0,
                    included: true,
                    category: fileInfo.category,
                    originalData: originalRowData,
                    originalHeaders
                });
            }

            return rows;
        } catch (error) {
            console.error(`Failed to extract data from "${fileInfo.fileName}":`, error);
            return [];
        }
    }

    private getPriceDividerForCategory(category?: string): number {
        const dividers = {
            ...DEFAULT_PRICE_DIVIDERS,
            ...this.priceDividerSubject.value
        };

        if (category && dividers[category] !== undefined) {
            return dividers[category];
        }
        if (dividers['Bonded'] !== undefined) {
            return dividers['Bonded'];
        }
        const firstDivider = Object.values(dividers).find(value => typeof value === 'number');
        return typeof firstDivider === 'number' ? firstDivider : 1;
    }

    getProcessedData(): ProcessedDataRow[] {
        return this.processedDataSubject.value;
    }

    updateRowCount(index: number, count: number): void {
        const currentData = this.processedDataSubject.value;
        if (index >= 0 && index < currentData.length) {
            currentData[index].count = count;
            this.processedDataSubject.next([...currentData]);
        }
    }

    updateRowIncluded(index: number, included: boolean): void {
        const currentData = this.processedDataSubject.value;
        if (index >= 0 && index < currentData.length) {
            currentData[index].included = included;
            this.processedDataSubject.next([...currentData]);
        }
    }

    hasSupplierFiles(): boolean {
        return this.supplierFilesSubject.value.length > 0;
    }

    clearAll(): void {
        this.supplierFilesSubject.next([]);
        this.processedDataSubject.next([]);
    }

    setPriceDivider(divider: number, category?: string): void {
        const current = this.priceDividerSubject.value;
        let updated: PriceDividerMap;

        if (category) {
            updated = {
                ...DEFAULT_PRICE_DIVIDERS,
                ...current,
                [category]: divider
            };
        } else {
            const categories = Object.keys({ ...DEFAULT_PRICE_DIVIDERS, ...current });
            updated = categories.reduce((map, key) => {
                map[key] = divider;
                return map;
            }, {} as PriceDividerMap);
        }

        this.priceDividerSubject.next(updated);
        if (this.supplierFilesSubject.value.length > 0) {
            void this.processSupplierFiles();
        }
    }

    getPriceDivider(category?: string): number {
        return this.getPriceDividerForCategory(category);
    }

    getPriceDividers(): PriceDividerMap {
        return {
            ...DEFAULT_PRICE_DIVIDERS,
            ...this.priceDividerSubject.value
        };
    }

    setExcelData(data: ExcelProcessedData): void {
        this.excelDataSubject.next(data);
    }

    getExcelData(): ExcelProcessedData | null {
        return this.excelDataSubject.value;
    }

    clearExcelData(): void {
        this.excelDataSubject.next(null);
    }

    setSeparateFreshProvisions(separate: boolean): void {
        this.separateFreshProvisionsSubject.next(separate);
    }

    getSeparateFreshProvisions(): boolean {
        return this.separateFreshProvisionsSubject.value;
    }

    async updateFileTopLeftCell(fileName: string, topLeftCell: string): Promise<void> {
        const currentFiles = this.supplierFilesSubject.value;
        const fileIndex = currentFiles.findIndex(f => f.fileName === fileName);
        if (fileIndex === -1) {
            return;
        }

        const fileInfo = currentFiles[fileIndex];
        const updatedFileInfo = await this.analyzeFile(fileInfo.file, topLeftCell, fileInfo.category);

        const updatedFiles = [...currentFiles];
        updatedFiles[fileIndex] = updatedFileInfo;

        this.supplierFilesSubject.next(updatedFiles);
        await this.processSupplierFiles();
    }
}
