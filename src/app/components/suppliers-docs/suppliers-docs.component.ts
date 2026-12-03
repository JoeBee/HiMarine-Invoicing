import { Component, OnInit, DestroyRef, inject } from '@angular/core';

import { FormsModule } from '@angular/forms';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import * as XLSX from 'xlsx';
import { DataService, SupplierFileInfo } from '../../services/data.service';
import { LoggingService } from '../../services/logging.service';
import { TOP_LEFT_CELL_OPTIONS, isValidCellReference, openFileInNewTab } from '../../utils/file.utils';

@Component({
    selector: 'app-suppliers-docs',
    standalone: true,
    imports: [FormsModule],
    templateUrl: './suppliers-docs.component.html',
    styleUrl: './suppliers-docs.component.scss'
})
export class SuppliersDocsComponent implements OnInit {
    private readonly dataService = inject(DataService);
    private readonly loggingService = inject(LoggingService);
    private readonly destroyRef = inject(DestroyRef);

    readonly topLeftCellOptions = TOP_LEFT_CELL_OPTIONS;

    supplierFiles: SupplierFileInfo[] = [];
    isDragging = false;
    isProcessing = false;
    showConfirmDialog = false;
    hoveredDropzone: string | null = null;
    priceDividerBonded = 0.9;
    priceDividerProvisions = 0.9;
    initialPriceDividers: Record<string, number> = { Bonded: 0.9, Provisions: 0.9 };
    previewDialogVisible = false;
    previewDialogHeaders: string[] = [];
    previewDialogRows: string[][] = [];
    previewDialogFileName = '';
    previewTopLeftHeader = '';
    previewDialogHighlightIndexes: number[] = [];
    columnInfoDialogVisible = false;
    columnInfoDialogTitle = '';
    columnInfoDialogDescription = '';
    columnInfoDialogItems: string[] = [];
    columnInfoDialogFootnote = '';

    private readonly columnInfoConfig: Record<'description' | 'price' | 'unit' | 'remarks', {
        title: string;
        description: string;
        items: string[];
        footnote?: string;
    }> = {
        description: {
            title: 'Description Column Auto-Mapping',
            description: 'We auto-select the Description column when an Excel header includes one of these values:',
            items: [
                '"description"',
                '"descrption"',
                '"product"',
                '"item"',
                '"name"',
                '"product description"',
                '"product description (en)"'
            ],
            footnote: 'Matching uses case-insensitive partial matching (includes).'
        },
        price: {
            title: 'Price Column Auto-Mapping',
            description: 'We auto-select the Price column when an Excel header includes one of these values (and header length is less than 25 characters):',
            items: [
                '"price"',
                '"cost"',
                '"unit aud"',
                '"value"',
                '"precio"'
            ],
            footnote: 'Matching uses case-insensitive partial matching (includes) and requires header length < 25 characters.'
        },
        unit: {
            title: 'Unit Column Auto-Mapping',
            description: 'We auto-select the Unit column when an Excel header exactly matches one of these values:',
            items: [
                '"unit"',
                '"units"',
                '"uom"',
                '"uoms"',
                '"u.m."',
                '"um"',
                '"u.o.m."',
                '"u m"'
            ],
            footnote: 'Matching is case-insensitive exact match (===) after trimming.'
        },
        remarks: {
            title: 'Remarks Column Auto-Mapping',
            description: 'We auto-select the Remarks column when an Excel header includes one of these values:',
            items: [
                '"remark"',
                '"comment"',
                '"comentarios"',
                '"presentation"'
            ],
            footnote: 'Matching uses case-insensitive partial matching (includes).'
        }
    };

    ngOnInit(): void {
        const priceDividers = this.dataService.getPriceDividers();
        this.priceDividerBonded = priceDividers['Bonded'] ?? 0.9;
        this.priceDividerProvisions = priceDividers['Provisions'] ?? 0.9;
        this.initialPriceDividers = {
            Bonded: this.priceDividerBonded,
            Provisions: this.priceDividerProvisions
        };

        this.dataService.supplierFiles$
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe(files => {
                this.supplierFiles = files;
                this.loggingService.logDataProcessing('files_updated', {
                    fileCount: files.length,
                    hasData: files.some(f => f.hasData === true)
                }, 'SuppliersDocsComponent');
            });
    }

    onDragOver(event: DragEvent, category?: string): void {
        event.preventDefault();
        event.stopPropagation();
        this.isDragging = true;
        this.hoveredDropzone = category || null;
    }

    onDragLeave(event: DragEvent): void {
        event.preventDefault();
        event.stopPropagation();
        this.isDragging = false;
        this.hoveredDropzone = null;
    }

    async onDrop(event: DragEvent, category?: string): Promise<void> {
        event.preventDefault();
        event.stopPropagation();
        this.isDragging = false;
        this.hoveredDropzone = null;

        const files = event.dataTransfer?.files;
        if (files) {
            this.loggingService.logUserAction('files_dropped', {
                category: category || 'unknown',
                filesCount: files.length,
                fileNames: Array.from(files).map(f => f.name)
            }, 'SuppliersDocsComponent');

            await this.processFiles(files, category);
        }
    }

    onFileSelect(event: Event, category?: string): void {
        const input = event.target as HTMLInputElement;
        if (input.files && input.files.length > 0) {
            void this.processFiles(input.files, category);
            input.value = '';
        }
    }

    async processFiles(fileList: FileList, category?: string): Promise<void> {
        this.isProcessing = true;
        const files = Array.from(fileList).filter(f =>
            f.name.toLowerCase().endsWith('.xlsx') || f.name.toLowerCase().endsWith('.xls')
        );

        if (files.length > 0) {
            files.forEach(file => {
                this.loggingService.logFileUpload(
                    file.name,
                    file.size,
                    file.type,
                    category || 'unknown',
                    'SuppliersDocsComponent'
                );
            });

            try {
                await this.dataService.addSupplierFiles(files, category);
                await this.dataService.processSupplierFiles();

                this.loggingService.logDataProcessing('files_processed_successfully', {
                    fileCount: files.length,
                    category: category || 'unknown',
                    fileNames: files.map(f => f.name)
                }, 'SuppliersDocsComponent');

                const latestDividers = this.dataService.getPriceDividers();
                this.initialPriceDividers = {
                    Bonded: latestDividers['Bonded'] ?? this.priceDividerBonded,
                    Provisions: latestDividers['Provisions'] ?? this.priceDividerProvisions
                };
                this.priceDividerBonded = this.initialPriceDividers['Bonded'];
                this.priceDividerProvisions = this.initialPriceDividers['Provisions'];
            } catch (error) {
                this.loggingService.logError(error as Error, 'file_processing', 'SuppliersDocsComponent', {
                    fileCount: files.length,
                    category: category || 'unknown'
                });
            }
        } else {
            this.loggingService.logUserAction('invalid_files_selected', {
                totalFiles: fileList.length,
                validFiles: 0,
                category: category || 'unknown'
            }, 'SuppliersDocsComponent');
        }
        this.isProcessing = false;
    }

    triggerFileInput(category?: string): void {
        const fileInput = document.getElementById(category ? `fileInput-${category}` : 'fileInput') as HTMLInputElement | null;
        fileInput?.click();
    }

    clearAllFiles(): void {
        this.loggingService.logButtonClick('clear_all_files_requested', 'SuppliersDocsComponent', {
            currentFileCount: this.supplierFiles.length
        });
        this.showConfirmDialog = true;
    }

    confirmClearAll(): void {
        this.loggingService.logUserAction('clear_all_files_confirmed', {
            filesCleared: this.supplierFiles.length
        }, 'SuppliersDocsComponent');
        this.dataService.clearAll();
        this.showConfirmDialog = false;
    }

    cancelClearAll(): void {
        this.loggingService.logButtonClick('clear_all_files_cancelled', 'SuppliersDocsComponent');
        this.showConfirmDialog = false;
    }

    canPreviewFile(fileInfo: SupplierFileInfo): boolean {
        return !!fileInfo.file && isValidCellReference(fileInfo.topLeftCell);
    }

    openFile(fileInfo: SupplierFileInfo): void {
        this.loggingService.logUserAction('file_opened', {
            fileName: fileInfo.fileName,
            fileSize: fileInfo.file.size,
            category: fileInfo.category
        }, 'SuppliersDocsComponent');
        openFileInNewTab(fileInfo.file);
    }

    async viewFilePreview(fileInfo: SupplierFileInfo): Promise<void> {
        if (!this.canPreviewFile(fileInfo)) {
            return;
        }

        this.loggingService.logButtonClick('supplier_file_preview_requested', 'SuppliersDocsComponent', {
            fileName: fileInfo.fileName,
            category: fileInfo.category
        });

        let headers: string[] = [];
        let rows: string[][] = [];

        const processedRows = this.dataService.getProcessedData()
            .filter(row => row.fileName === fileInfo.fileName);

        if (processedRows.length > 0 && processedRows[0].originalHeaders && processedRows[0].originalHeaders.length > 0) {
            headers = processedRows[0].originalHeaders.map(header => header != null ? String(header) : '');
            rows = processedRows.slice(0, 4).map(row => (row.originalData || []).map(cell => cell != null ? String(cell) : ''));
        } else {
            const fallbackPreview = await this.buildPreviewDirectlyFromFile(fileInfo);
            headers = fallbackPreview.headers;
            rows = fallbackPreview.rows;

            if (headers.length === 0 || rows.length === 0) {
                this.loggingService.logUserAction('supplier_file_preview_unavailable', {
                    fileName: fileInfo.fileName
                }, 'SuppliersDocsComponent');
            }
        }

        const { trimmedHeaders, trimmedRows } = this.trimPreviewData(headers, rows);

        this.previewDialogHeaders = trimmedHeaders;
        this.previewDialogRows = trimmedRows;
        this.previewTopLeftHeader = trimmedHeaders.length > 0 ? trimmedHeaders[0] : '';
        this.previewDialogFileName = fileInfo.fileName;
        this.previewDialogHighlightIndexes = this.getPreviewHighlightIndexes(fileInfo, trimmedHeaders.length);
        this.previewDialogVisible = true;
    }

    closePreviewDialog(): void {
        this.previewDialogVisible = false;
        this.previewDialogHighlightIndexes = [];
    }

    onPriceDividerChange(category: 'Bonded' | 'Provisions'): void {
        const newValue = category === 'Bonded' ? this.priceDividerBonded : this.priceDividerProvisions;
        const previousValue = this.initialPriceDividers[category] ?? 0.9;

        this.loggingService.logFormSubmission('price_divider_change', {
            category,
            newValue,
            previousValue
        }, 'SuppliersDocsComponent');

        this.dataService.setPriceDivider(newValue, category);
        this.initialPriceDividers = {
            ...this.initialPriceDividers,
            [category]: newValue
        };
    }

    getPriceDividerDescription(category: 'Bonded' | 'Provisions'): string {
        const value = category === 'Bonded' ? this.priceDividerBonded : this.priceDividerProvisions;
        if (!Number.isFinite(value) || value <= 0) {
            return 'Price Divider (enter a value greater than 0 to calculate adjustment)';
        }

        const formattedValue = Number(value.toFixed(2)).toString();
        const percentChange = (1 / value - 1) * 100;

        if (Math.abs(percentChange) < 0.5) {
            return `Price Divider (${formattedValue} keeps prices roughly the same (~0%))`;
        }

        const direction = percentChange >= 0 ? 'increases' : 'decreases';
        const roundedPercent = Math.round(Math.abs(percentChange));
        return `Price Divider (${formattedValue} ${direction} prices by ~${roundedPercent}%)`;
    }

    isPreviewColumnHighlighted(index: number): boolean {
        return this.previewDialogHighlightIndexes.includes(index);
    }

    private trimPreviewData(headers: string[], rows: string[][]): { trimmedHeaders: string[]; trimmedRows: string[][] } {
        const columnCount = Math.max(headers.length, ...rows.map(row => row.length), 0);
        let lastIndexWithData = columnCount - 1;

        while (lastIndexWithData >= 0) {
            const headerValue = (headers[lastIndexWithData] || '').trim();
            const hasDataInColumn = rows.some(row => (row[lastIndexWithData] || '').trim() !== '');
            if (headerValue !== '' || hasDataInColumn) {
                break;
            }
            lastIndexWithData--;
        }

        if (lastIndexWithData < 0) {
            return { trimmedHeaders: [], trimmedRows: [] };
        }

        return {
            trimmedHeaders: headers.slice(0, lastIndexWithData + 1),
            trimmedRows: rows.map(row => row.slice(0, lastIndexWithData + 1))
        };
    }

    private getPreviewHighlightIndexes(fileInfo: SupplierFileInfo, columnCount: number): number[] {
        const indexes = new Set<number>();

        if (!isValidCellReference(fileInfo.topLeftCell)) {
            return [];
        }

        const baseColumn = XLSX.utils.decode_cell(fileInfo.topLeftCell.toUpperCase()).c;
        const addIndex = (columnRef?: string, headerValue?: string) => {
            if (!columnRef || columnRef === 'NOT FOUND') {
                if (!headerValue) return;
                const matchIndex = this.previewDialogHeaders.findIndex(header =>
                    header && header.trim().toLowerCase() === headerValue.trim().toLowerCase()
                );
                if (matchIndex >= 0 && matchIndex < columnCount) {
                    indexes.add(matchIndex);
                }
                return;
            }

            try {
                const columnIndex = XLSX.utils.decode_col(columnRef) - baseColumn;
                if (columnIndex >= 0 && columnIndex < columnCount) {
                    indexes.add(columnIndex);
                }
            } catch {
                if (headerValue) {
                    const fallbackIndex = this.previewDialogHeaders.findIndex(header =>
                        header && header.trim().toLowerCase() === headerValue.trim().toLowerCase()
                    );
                    if (fallbackIndex >= 0 && fallbackIndex < columnCount) {
                        indexes.add(fallbackIndex);
                    }
                }
            }
        };

        addIndex(fileInfo.descriptionColumn, fileInfo.descriptionHeader);
        addIndex(fileInfo.priceColumn, fileInfo.priceHeader);
        addIndex(fileInfo.unitColumn, fileInfo.unitHeader);
        addIndex(fileInfo.remarksColumn, fileInfo.remarksHeader);

        return Array.from(indexes.values()).sort((a, b) => a - b);
    }

    private async buildPreviewDirectlyFromFile(fileInfo: SupplierFileInfo): Promise<{ headers: string[]; rows: string[][] }> {
        try {
            const buffer = await fileInfo.file.arrayBuffer();
            const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            if (!worksheet) {
                return { headers: [], rows: [] };
            }
            return this.extractPreviewFromWorksheet(worksheet, fileInfo);
        } catch (error) {
            this.loggingService.logError(error as Error, 'supplier_file_preview_read_error', 'SuppliersDocsComponent', {
                fileName: fileInfo.fileName
            });
            return { headers: [], rows: [] };
        }
    }

    openColumnInfoDialog(column: 'description' | 'price' | 'unit' | 'remarks'): void {
        const config = this.columnInfoConfig[column];
        if (!config) return;

        this.columnInfoDialogTitle = config.title;
        this.columnInfoDialogDescription = config.description;
        this.columnInfoDialogItems = [...config.items];
        this.columnInfoDialogFootnote = config.footnote ?? '';
        this.columnInfoDialogVisible = true;
    }

    closeColumnInfoDialog(): void {
        this.columnInfoDialogVisible = false;
        this.columnInfoDialogTitle = '';
        this.columnInfoDialogDescription = '';
        this.columnInfoDialogItems = [];
        this.columnInfoDialogFootnote = '';
    }

    private extractPreviewFromWorksheet(worksheet: XLSX.WorkSheet, fileInfo: SupplierFileInfo): { headers: string[]; rows: string[][] } {
        if (!isValidCellReference(fileInfo.topLeftCell)) {
            return { headers: [], rows: [] };
        }

        const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:A1');
        const topLeft = XLSX.utils.decode_cell(fileInfo.topLeftCell.toUpperCase());

        const headers: string[] = [];
        for (let col = topLeft.c; col <= range.e.c; col++) {
            const cell = worksheet[XLSX.utils.encode_cell({ r: topLeft.r, c: col })];
            headers.push(cell && cell.v != null ? String(cell.v) : '');
        }

        const rows: string[][] = [];
        for (let row = topLeft.r + 1; row <= range.e.r && rows.length < 4; row++) {
            const rowData: string[] = [];
            let hasData = false;

            for (let col = topLeft.c; col <= range.e.c; col++) {
                const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
                const value = cell && cell.v != null ? String(cell.v) : '';
                if (value.trim() !== '') {
                    hasData = true;
                }
                rowData.push(value);
            }

            if (hasData) {
                rows.push(rowData);
            }
        }

        return { headers, rows };
    }

    getTopLeftCellOptions(): readonly string[] {
        return this.topLeftCellOptions;
    }

    onTopLeftCellChange(event: Event, fileInfo: SupplierFileInfo): void {
        const input = event.target as HTMLInputElement;
        let value = input.value.toUpperCase();

        const regex = /^[A-Z][0-9]{1,2}$/;
        if (value && !regex.test(value)) {
            value = value.replace(/[^A-Z0-9]/g, '');
            if (value && !/^[A-Z]/.test(value)) {
                value = '';
            }
            const match = value.match(/^([A-Z])([0-9]{0,2})/);
            if (match) {
                value = match[0];
            } else if (value.length > 0 && /^[A-Z]/.test(value)) {
                value = value.charAt(0);
            }
        }

        input.value = value;
        fileInfo.topLeftCell = value;

        if (isValidCellReference(value)) {
            input.removeAttribute('list');
            void this.reanalyzeFileWithTopLeft(fileInfo, value);
        } else if (!value || value === 'NOT FOUND') {
            fileInfo.rowCount = 0;
            fileInfo.descriptionColumn = 'NOT FOUND';
            fileInfo.priceColumn = 'NOT FOUND';
            fileInfo.unitColumn = 'NOT FOUND';
            fileInfo.remarksColumn = 'NOT FOUND';
            fileInfo.descriptionHeader = 'NOT FOUND';
            fileInfo.priceHeader = 'NOT FOUND';
            fileInfo.unitHeader = 'NOT FOUND';
            fileInfo.remarksHeader = 'NOT FOUND';
        }
    }

    validateTopLeftCell(fileInfo: SupplierFileInfo): void {
        if (fileInfo.topLeftCell && fileInfo.topLeftCell !== 'NOT FOUND' && !isValidCellReference(fileInfo.topLeftCell)) {
            fileInfo.topLeftCell = 'NOT FOUND';
            fileInfo.rowCount = 0;
        }
    }

    private async reanalyzeFileWithTopLeft(fileInfo: SupplierFileInfo, topLeftCell: string): Promise<void> {
        try {
            await this.dataService.updateFileTopLeftCell(fileInfo.fileName, topLeftCell);
            this.loggingService.logUserAction('top_left_cell_changed', {
                fileName: fileInfo.fileName,
                newTopLeftCell: topLeftCell
            }, 'SuppliersDocsComponent');
        } catch (error) {
            this.loggingService.logError(error as Error, 'reanalyze_file_error', 'SuppliersDocsComponent', {
                fileName: fileInfo.fileName,
                topLeftCell
            });
        }
    }
}
