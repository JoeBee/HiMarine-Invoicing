import { Component, OnInit, inject } from '@angular/core';
import { DecimalPipe } from '@angular/common';
import * as XLSX from 'xlsx';
import { DataService, ExcelProcessedData, ExcelItemData } from '../../services/data.service';
import { LoggingService } from '../../services/logging.service';
import { detectCurrency, parseNumericValue } from '../../utils/currency.utils';

interface TabData {
    recordsWithTotal: number;
    sumOfTotals: number;
    currency: string;
}

interface ExcelData {
    [tabName: string]: TabData;
}

@Component({
    selector: 'app-captains-order',
    standalone: true,
    imports: [DecimalPipe],
    templateUrl: './captains-order.component.html',
    styleUrl: './captains-order.component.scss'
})
export class CaptainsOrderComponent implements OnInit {
    private readonly dataService = inject(DataService);
    private readonly loggingService = inject(LoggingService);

    isDragOver = false;
    uploadedFile: File | null = null;
    isProcessing = false;
    excelData: ExcelData | null = null;
    errorMessage = '';

    ngOnInit(): void {
        // Restore previously uploaded summary when navigating back to this tab
        const existing = this.dataService.getExcelData();
        if (existing) {
            const restored: ExcelData = {};
            for (const [tabName, tabInfo] of Object.entries(existing)) {
                restored[tabName] = {
                    recordsWithTotal: tabInfo.recordsWithTotal,
                    sumOfTotals: tabInfo.sumOfTotals,
                    currency: tabInfo.items[0]?.currency ?? ''
                };
            }
            this.excelData = restored;
        }
    }

    onDragOver(event: DragEvent): void {
        event.preventDefault();
        event.stopPropagation();
        this.isDragOver = true;
    }

    onDragLeave(event: DragEvent): void {
        event.preventDefault();
        event.stopPropagation();
        this.isDragOver = false;
    }

    onDrop(event: DragEvent): void {
        event.preventDefault();
        event.stopPropagation();
        this.isDragOver = false;

        const files = event.dataTransfer?.files;
        if (files && files.length > 0) {
            this.handleFile(files[0]);
        }
    }

    onFileSelected(event: Event): void {
        const input = event.target as HTMLInputElement;
        if (input.files && input.files.length > 0) {
            this.handleFile(input.files[0]);
            input.value = '';
        }
    }

    private handleFile(file: File): void {
        this.loggingService.logFileUpload(file.name, file.size, file.type, 'captains_order', 'CaptainsOrderComponent');

        const validTypes = [
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'application/vnd.ms-excel'
        ];

        if (!validTypes.includes(file.type) && !file.name.match(/\.(xlsx|xls)$/i)) {
            this.errorMessage = 'Please upload a valid Excel file (.xlsx or .xls)';
            this.loggingService.logError(
                `Invalid file type: ${file.type}`,
                'file_validation',
                'CaptainsOrderComponent',
                {
                    fileName: file.name,
                    fileSize: file.size,
                    fileType: file.type,
                    expectedTypes: validTypes
                }
            );
            return;
        }

        this.uploadedFile = file;
        this.errorMessage = '';
        void this.processExcelFile(file);
    }

    private async processExcelFile(file: File): Promise<void> {
        this.isProcessing = true;
        this.excelData = null;

        try {
            const { summary, detailed } = await this.parseExcelFileOnce(file);
            this.excelData = summary;
            this.dataService.setExcelData(detailed);
        } catch (error) {
            this.errorMessage = 'Error processing Excel file. Please ensure it has the required tabs and format.';
            this.loggingService.logError(
                error as Error,
                'excel_file_processing',
                'CaptainsOrderComponent',
                {
                    fileName: file.name,
                    fileSize: file.size,
                    fileType: file.type,
                    processingStep: 'excel_processing',
                    allTabs: true
                }
            );
        } finally {
            this.isProcessing = false;
        }
    }

    private async parseExcelFileOnce(file: File): Promise<{ summary: ExcelData; detailed: ExcelProcessedData }> {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(new Uint8Array(buffer), { type: 'array' });

        const summary: ExcelData = {};
        const detailed: ExcelProcessedData = {};

        for (const tabName of workbook.SheetNames) {
            const worksheet = workbook.Sheets[tabName];
            if (!worksheet) {
                continue;
            }
            const parsedTab = this.processTab(worksheet, tabName);
            summary[tabName] = {
                recordsWithTotal: parsedTab.recordsWithTotal,
                sumOfTotals: parsedTab.sumOfTotals,
                currency: parsedTab.currency
            };
            detailed[tabName] = {
                recordsWithTotal: parsedTab.recordsWithTotal,
                sumOfTotals: parsedTab.sumOfTotals,
                items: parsedTab.items
            };
        }

        return { summary, detailed };
    }

    private processTab(
        worksheet: XLSX.WorkSheet,
        tabName: string
    ): { recordsWithTotal: number; sumOfTotals: number; currency: string; items: ExcelItemData[] } {
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false }) as unknown[][];

        let detectedCurrency = '';
        for (let i = 1; i < jsonData.length; i++) {
            const row = jsonData[i];
            if (!row || row.length < 7) {
                continue;
            }
            if (row[5]) {
                const currency = detectCurrency(String(row[5]));
                if (currency) {
                    detectedCurrency = currency;
                    break;
                }
            }
            if (row[6]) {
                const currency = detectCurrency(String(row[6]));
                if (currency) {
                    detectedCurrency = currency;
                    break;
                }
            }
        }

        let recordsWithTotal = 0;
        let sumOfTotals = 0;
        const items: ExcelItemData[] = [];

        for (let i = 1; i < jsonData.length; i++) {
            const row = jsonData[i];
            if (!row || row.length < 7) {
                continue;
            }
            const descriptionCell = String(row[1] ?? '').trim();
            if (!descriptionCell) {
                continue;
            }

            const totalValue = parseNumericValue(row[6] as string | number) ?? 0;
            if (totalValue > 0) {
                recordsWithTotal++;
                sumOfTotals += totalValue;

                items.push({
                    pos: parseNumericValue(row[0] as string | number) || recordsWithTotal,
                    description: String(row[1] ?? ''),
                    remark: String(row[2] ?? ''),
                    unit: String(row[3] ?? 'EACH'),
                    qty: parseNumericValue(row[4] as string | number) || 1,
                    price: parseNumericValue(row[5] as string | number) ?? 0,
                    total: totalValue,
                    tabName,
                    currency: detectedCurrency
                });
            }
        }

        return { recordsWithTotal, sumOfTotals, currency: detectedCurrency, items };
    }

    getSummaryTabs(): string[] {
        if (!this.excelData) return [];
        return Object.keys(this.excelData).filter(tab => tab.toUpperCase() !== 'COVER SHEET');
    }

    getTotalRecords(): number {
        if (!this.excelData) return 0;
        return this.getSummaryTabs().reduce((total, tab) => total + (this.excelData![tab]?.recordsWithTotal || 0), 0);
    }

    getGrandTotal(): number {
        if (!this.excelData) return 0;
        return this.getSummaryTabs().reduce((total, tab) => total + (this.excelData![tab]?.sumOfTotals || 0), 0);
    }

    getPrimaryCurrency(): string {
        if (!this.excelData) return '';

        const currencyCount: Record<string, number> = {};
        for (const tab of this.getSummaryTabs()) {
            const currency = this.excelData[tab]?.currency;
            if (currency) {
                currencyCount[currency] = (currencyCount[currency] || 0) + 1;
            }
        }

        let maxCount = 0;
        let mostCommonCurrency = '';
        for (const [currency, count] of Object.entries(currencyCount)) {
            if (count > maxCount) {
                maxCount = count;
                mostCommonCurrency = currency;
            }
        }
        return mostCommonCurrency;
    }

    getTabCurrency(tab: string): string {
        return this.excelData?.[tab]?.currency || '';
    }
}
