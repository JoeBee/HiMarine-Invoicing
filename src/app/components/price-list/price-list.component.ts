import { Component, OnInit, DestroyRef, inject } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import * as ExcelJS from 'exceljs';
import { DataService, ProcessedDataRow } from '../../services/data.service';
import { LoggingService } from '../../services/logging.service';
import { FRESH_PROVISIONS_LIST, NOT_FRESH } from '../../constants/fresh-provisions.constants';
import { COUNTRIES } from '../../constants/countries.constants';
import { CURRENCY_SYMBOL_MAP, CurrencyCode, getCurrencyExcelFormat } from '../../utils/currency.utils';
import { downloadBlob } from '../../utils/file.utils';

interface SortState {
    column: string;
    direction: 'asc' | 'desc';
}

@Component({
    selector: 'app-price-list',
    standalone: true,
    imports: [CommonModule, FormsModule],
    templateUrl: './price-list.component.html',
    styleUrl: './price-list.component.scss',
    host: {
        '(document:click)': 'onDocumentClick($event)'
    }
})
export class PriceListComponent implements OnInit {
    private readonly dataService = inject(DataService);
    private readonly loggingService = inject(LoggingService);
    private readonly destroyRef = inject(DestroyRef);
    // Price List functionality
    processedData: ProcessedDataRow[] = [];
    filteredData: ProcessedDataRow[] = [];
    hasProcessedFiles = false; // Track if files have been processed
    sortState: SortState = { column: '', direction: 'asc' };

    // Filter properties
    selectedFileName = '';
    selectedDescription = '';
    descriptionTextFilter = '';
    availableFileNames: string[] = [];
    commonDescriptions = ['Beer', 'Cheese', 'Ice', 'Provision'];

    // Row expansion properties
    expandedRowIndex: number | null = null;

    // Select all functionality - REMOVED


    // Invalid price tracking
    invalidPriceRecords: ProcessedDataRow[] = [];
    showInvalidPriceDialog = false;

    // Company selection for export
    selectedCompany: string = 'EOS';

    // Currency selection
    selectedCurrency: string = '';

    // Export filename
    exportFileName: string = '';

    // Country selection
    selectedCountry: string = '';

    // Country names
    countries = COUNTRIES;

    ngOnInit(): void {
        this.updateExportFileName();

        this.dataService.processedData$
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe(data => {
                this.processedData = data;
                this.filteredData = [...data];
                this.updateAvailableFileNames();
                this.updateCommonDescriptions();
                this.applyFilters();
                this.updateExportFileName();
                this.hasProcessedFiles = data.length > 0;

                this.loggingService.logDataProcessing('data_loaded', {
                    totalRecords: data.length,
                    filteredRecords: this.filteredData.length
                }, 'PriceListComponent');
            });

        this.dataService.priceDivider$
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe(() => {
                this.applyFilters();
            });
    }


    // Select all methods removed

    isSectionHeading(row: ProcessedDataRow): boolean {
        // Section heading has description but no price, unit, or remarks
        return !!row.description && isNaN(row.price) && !row.unit && !row.remarks;
    }

    isPriceValid(price: any): boolean {
        return typeof price === 'number' && !isNaN(price) && isFinite(price);
    }

    isInvalidRow(row: ProcessedDataRow): boolean {
        // Check if row has description but no valid price
        if (!row.description || !this.isPriceValid(row.price)) {
            const descLower = row.description?.toLowerCase().trim() || '';
            
            // Exclude rows that look like headers/footers
            const invalidPatterns = [
                /^director$/i,
                /^master$/i,
                /@.*\.(com|net|org|edu|gov)/i, // Email addresses
                /^nb:\s*email/i, // "NB: Email" patterns
                /^email/i
            ];
            
            // Check if description matches any invalid pattern
            for (const pattern of invalidPatterns) {
                if (pattern.test(descLower)) {
                    return true;
                }
            }
            
            // Exclude rows with description but no price that are clearly not data
            if (descLower && !this.isPriceValid(row.price) && !row.unit && !row.remarks) {
                // If it's a single word or very short text, likely a header/footer
                if (descLower.split(/\s+/).length <= 2 && descLower.length < 50) {
                    return true;
                }
            }
        }
        
        return false;
    }

    validatePrices(): void {
        this.invalidPriceRecords = this.processedData.filter(row => 
            !this.isPriceValid(row.price) && !this.isSectionHeading(row)
        );
    }

    getValidPriceRecords(): ProcessedDataRow[] {
        return this.processedData.filter(row =>
            !this.isInvalidRow(row) && (this.isPriceValid(row.price) || this.isSectionHeading(row))
        );
    }

    showInvalidPricesDialog(): void {
        this.validatePrices();
        this.showInvalidPriceDialog = true;
    }

    closeInvalidPriceDialog(): void {
        this.showInvalidPriceDialog = false;
    }

    sortData(column: string): void {
        if (this.sortState.column === column) {
            this.sortState.direction = this.sortState.direction === 'asc' ? 'desc' : 'asc';
        } else {
            this.sortState.column = column;
            this.sortState.direction = 'asc';
        }

        const dir = this.sortState.direction === 'asc' ? 1 : -1;
        this.filteredData.sort((a, b) => {
            if (column === 'price') {
                const aValid = this.isPriceValid(a.price);
                const bValid = this.isPriceValid(b.price);
                if (!aValid && !bValid) return 0;
                if (!aValid) return 1;
                if (!bValid) return -1;
                return (a.price - b.price) * dir;
            }

            let aValue = '';
            let bValue = '';
            switch (column) {
                case 'fileName':
                    aValue = (a.fileName || '').toLowerCase();
                    bValue = (b.fileName || '').toLowerCase();
                    break;
                case 'category':
                    aValue = (a.category || 'N/A').toLowerCase();
                    bValue = (b.category || 'N/A').toLowerCase();
                    break;
                case 'description':
                    aValue = (a.description || '').toLowerCase();
                    bValue = (b.description || '').toLowerCase();
                    break;
                case 'unit':
                    aValue = (a.unit || '').toLowerCase();
                    bValue = (b.unit || '').toLowerCase();
                    break;
                case 'remarks':
                    aValue = (a.remarks || '').toLowerCase();
                    bValue = (b.remarks || '').toLowerCase();
                    break;
                default:
                    return 0;
            }

            return aValue.localeCompare(bValue) * dir;
        });
    }

    getSortIcon(column: string): string {
        if (this.sortState.column !== column) {
            return '↕️';
        }
        return this.sortState.direction === 'asc' ? '↑' : '↓';
    }

    updateAvailableFileNames(): void {
        const uniqueFileNames = [...new Set(this.processedData.map(row => row.fileName))];
        this.availableFileNames = uniqueFileNames.sort();
    }

    updateCommonDescriptions(): void {
        // Keep the predefined list: Beer, Cheese, Ice, Provision
        // No need to dynamically update since we want only these specific options
        this.commonDescriptions = ['Beer', 'Cheese', 'Ice', 'Provision'];
    }

    onFileNameFilterChange(): void {
        this.applyFilters();
    }

    onDescriptionFilterChange(): void {
        this.applyFilters();
    }

    onDescriptionTextFilterChange(): void {
        this.applyFilters();
    }

    applyFilters(): void {
        let filtered = [...this.processedData];

        // First, filter out invalid rows (like "DIRECTOR", email addresses, etc.)
        filtered = filtered.filter(row => !this.isInvalidRow(row));

        // Filter by file name
        if (this.selectedFileName) {
            filtered = filtered.filter(row => row.fileName === this.selectedFileName);
        }

        // Filter by description (searches both Description and File Name columns)
        if (this.selectedDescription) {
            filtered = filtered.filter(row =>
                row.description.toLowerCase().includes(this.selectedDescription.toLowerCase()) ||
                row.fileName.toLowerCase().includes(this.selectedDescription.toLowerCase())
            );
        }

        // Filter by description text
        if (this.descriptionTextFilter.trim()) {
            const searchText = this.descriptionTextFilter.toLowerCase().trim();
            filtered = filtered.filter(row =>
                row.description.toLowerCase().includes(searchText)
            );
        }

        this.filteredData = filtered;
    }

    clearFilters(): void {
        this.selectedFileName = '';
        this.selectedDescription = '';
        this.descriptionTextFilter = '';
        this.applyFilters();
    }

    clearFileNameFilter(): void {
        this.selectedFileName = '';
        this.applyFilters();
    }

    clearDescriptionFilter(): void {
        this.selectedDescription = '';
        this.applyFilters();
    }

    toggleRowExpansion(index: number): void {
        if (this.expandedRowIndex === index) {
            this.expandedRowIndex = null;
        } else {
            this.expandedRowIndex = index;
        }
    }

    isRowExpanded(index: number): boolean {
        return this.expandedRowIndex === index;
    }

    onRowClick(index: number): void {
        this.toggleRowExpansion(index);
    }

    onDocumentClick(event: Event): void {
        const target = event.target as HTMLElement;
        if (!target.closest('.data-table')) {
            this.expandedRowIndex = null;
        }
    }

    async exportToExcel(): Promise<void> {
        this.loggingService.logButtonClick('export_to_excel', 'PriceListComponent', {
            totalRecords: this.processedData.length,
            selectedRecords: this.filteredData.length
        });

        try {
            const workbook = new ExcelJS.Workbook();
            const separateFreshProvisions = this.dataService.getSeparateFreshProvisions();
            const hasProvisionsData = this.hasProvisionsData();
            const hasBondData = this.hasBondData();

            this.createCoverSheet(workbook, hasProvisionsData, hasBondData, separateFreshProvisions);

            if (hasProvisionsData) {
                const provisionsData = separateFreshProvisions
                    ? this.getValidPriceRecords().filter(item => this.isProvisionItem(item) && !this.isFreshProvisionItem(item))
                    : this.getValidPriceRecords().filter(item => this.isProvisionItem(item));
                this.createItemsSheet(workbook, 'PROVISIONS', 'FF4472C4', provisionsData);

                if (separateFreshProvisions) {
                    const freshData = this.getValidPriceRecords().filter(item => this.isFreshProvisionItem(item));
                    this.createItemsSheet(workbook, 'FRESH PROVISIONS', 'FF4472C4', freshData);
                }
            }

            if (hasBondData) {
                const bondData = this.getValidPriceRecords().filter(item => this.isBondItem(item));
                this.createItemsSheet(workbook, 'BOND', 'FFB4C6E7', bondData);
            }

            this.applyCambriaFont(workbook);
            this.applyPrintSettings(workbook);

            const buffer = await workbook.xlsx.writeBuffer();
            const data = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

            let fileName = this.exportFileName.trim() || this.generateDefaultFileName();
            if (!fileName.toLowerCase().endsWith('.xlsx')) {
                fileName += '.xlsx';
            }

            downloadBlob(data, fileName);

            this.loggingService.logExport('excel_export_successful', {
                fileName,
                fileSize: data.size,
                totalRecords: this.processedData.length,
                selectedRecords: this.filteredData.length
            }, 'PriceListComponent');
        } catch (error) {
            this.loggingService.logError(error as Error, 'excel_export', 'PriceListComponent');
            alert('An error occurred while exporting the Price List to Excel. Please try again.');
        }
    }

    private applyCambriaFont(workbook: ExcelJS.Workbook): void {
        workbook.eachSheet(worksheet => {
            worksheet.eachRow({ includeEmpty: true }, row => {
                row.eachCell({ includeEmpty: true }, cell => {
                    const cellFont = cell.font || {};
                    cell.font = { ...cellFont, name: 'Cambria', size: cellFont.size || 11 };

                    const value = cell.value;
                    if (value && typeof value === 'object' && 'richText' in value && Array.isArray((value as ExcelJS.CellRichTextValue).richText)) {
                        const richTextValue = value as ExcelJS.CellRichTextValue;
                        richTextValue.richText = richTextValue.richText.map(part => ({
                            ...part,
                            font: { ...(part.font || {}), name: 'Cambria', size: part.font?.size || 11 }
                        }));
                        cell.value = richTextValue;
                    }
                });
            });
        });
    }

    private applyPrintSettings(workbook: ExcelJS.Workbook): void {
        workbook.eachSheet(worksheet => {
            const existingView = worksheet.views?.[0] ?? {};
            worksheet.views = [{ ...existingView, style: 'pageBreakPreview' }];

            worksheet.pageSetup.orientation = 'portrait';
            worksheet.pageSetup.paperSize = 9;
            worksheet.pageSetup.margins = {
                top: 0.59,
                bottom: 0.59,
                left: 0.393,
                right: 0.393,
                header: 0.314,
                footer: 0.314
            };
            worksheet.pageSetup.fitToPage = true;
            worksheet.pageSetup.fitToWidth = 1;
            worksheet.pageSetup.fitToHeight = 1;
            worksheet.pageSetup.horizontalCentered = true;
            worksheet.pageSetup.verticalCentered = false;
        });
    }

    private toUpperCellText(value: string | null | undefined): string {
        if (value === null || value === undefined) {
            return '';
        }
        return value.toString().toUpperCase();
    }

    private createCoverSheet(workbook: ExcelJS.Workbook, hasProvisionsData: boolean, hasBondData: boolean, separateFreshProvisions: boolean): void {
        const worksheet = workbook.addWorksheet('COVER SHEET');

        // Set tab color - white with green underline (using light green for tab color)
        worksheet.properties.tabColor = { argb: 'FF90EE90' }; // Light green

        // Remove grid lines from the worksheet
        worksheet.properties.showGridLines = false;

        // Set view options to hide gridlines
        worksheet.views = [{
            showGridLines: false
        }];

        // Set column widths to show all content properly
        worksheet.getColumn('A').width = 20;  // Column A
        worksheet.getColumn('B').width = 30;  // Column B (for email and labels)
        worksheet.getColumn('C').width = 15;  // Column C (for combined $ and - values)

        // Set default font formatting for column B - Cambria, Regular, size 16
        worksheet.getColumn('B').font = {
            name: 'Cambria',
            size: 16
        };

        // Add email (moved to B9 to match image) - based on selected company
        const email = this.selectedCompany === 'Hi Marine'
            ? 'office@himarinecompany.com'
            : 'office@eos-supply.co.uk';
        worksheet.getCell('B9').value = email;

        // Add PROVISIONS row (B14:C14) with dark blue background and white text - only if we have provisions data
        let currentRow = 14;
        if (hasProvisionsData) {
            const provisionsRow = worksheet.getRow(currentRow);
            provisionsRow.getCell(2).value = 'PROVISIONS';
            // Calculate the total row number dynamically based on data length
            // If separateFreshProvisions is false, include all provisions (including fresh) in PROVISIONS
            // If separateFreshProvisions is true, only include non-fresh provisions
            let provisionsDataLength: number;
            if (separateFreshProvisions) {
                provisionsDataLength = this.getValidPriceRecords().filter(item => this.isProvisionItem(item) && !this.isFreshProvisionItem(item)).length;
            } else {
                provisionsDataLength = this.getValidPriceRecords().filter(item => this.isProvisionItem(item)).length;
            }
            const provisionsTotalRow = provisionsDataLength + 3; // +1 for header, +2 for two rows below last data
            if (provisionsDataLength > 0) {
                provisionsRow.getCell(3).value = { formula: `PROVISIONS!G${provisionsTotalRow}` };
            } else {
                provisionsRow.getCell(3).value = 0; // No data, so total is 0
            }

            // Style PROVISIONS row - dark blue background with white text
            provisionsRow.getCell(2).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FFFFFFFF' }
            };
            provisionsRow.getCell(2).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF4472C4' }
            };
            provisionsRow.getCell(2).alignment = { horizontal: 'left' };
            provisionsRow.getCell(2).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };

            provisionsRow.getCell(3).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FF000000' }
            };
            provisionsRow.getCell(3).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFFFFFFF' }
            };
            provisionsRow.getCell(3).alignment = { horizontal: 'center' };
            provisionsRow.getCell(3).numFmt = this.getCurrencyFormat();
            provisionsRow.getCell(3).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };

            currentRow++;
        }

        // Add FRESH PROVISIONS row - only if we have provisions data AND separateFreshProvisions is enabled
        if (hasProvisionsData && separateFreshProvisions) {
            const freshProvisionsRow = worksheet.getRow(currentRow);
            freshProvisionsRow.getCell(2).value = 'FRESH PROVISIONS';
            // Calculate the total row number dynamically based on data length (only included items with valid prices)
            const freshProvisionsDataLength = this.getValidPriceRecords().filter(item => this.isFreshProvisionItem(item)).length;
            const freshProvisionsTotalRow = freshProvisionsDataLength + 3; // +1 for header, +2 for two rows below last data
            if (freshProvisionsDataLength > 0) {
                freshProvisionsRow.getCell(3).value = { formula: `'FRESH PROVISIONS'!G${freshProvisionsTotalRow}` };
            } else {
                freshProvisionsRow.getCell(3).value = 0; // No data, so total is 0
            }

            // Style FRESH PROVISIONS row - light blue background with black text
            freshProvisionsRow.getCell(2).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FF000000' }
            };
            freshProvisionsRow.getCell(2).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFB4C6E7' }
            };
            freshProvisionsRow.getCell(2).alignment = { horizontal: 'left' };
            freshProvisionsRow.getCell(2).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };

            freshProvisionsRow.getCell(3).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FF000000' }
            };
            freshProvisionsRow.getCell(3).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFFFFFFF' }
            };
            freshProvisionsRow.getCell(3).alignment = { horizontal: 'center' };
            freshProvisionsRow.getCell(3).numFmt = this.getCurrencyFormat();
            freshProvisionsRow.getCell(3).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };

            currentRow++;
        }

        // Add BOND row - only if we have bond data
        if (hasBondData) {
            const bondRow = worksheet.getRow(currentRow);
            bondRow.getCell(2).value = 'BOND';
            // Calculate the total row number dynamically based on data length (only included items with valid prices)
            const bondDataLength = this.getValidPriceRecords().filter(item => this.isBondItem(item)).length;
            const bondTotalRow = bondDataLength + 3; // +1 for header, +2 for two rows below last data
            if (bondDataLength > 0) {
                bondRow.getCell(3).value = { formula: `BOND!G${bondTotalRow}` };
            } else {
                bondRow.getCell(3).value = 0; // No data, so total is 0
            }

            // Style BOND row - light blue background with black text
            bondRow.getCell(2).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FF000000' }
            };
            bondRow.getCell(2).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFB4C6E7' }
            };
            bondRow.getCell(2).alignment = { horizontal: 'left' };
            bondRow.getCell(2).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };

            bondRow.getCell(3).font = {
                name: 'Cambria',
                bold: true,
                size: 16,
                color: { argb: 'FF000000' }
            };
            bondRow.getCell(3).fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFFFFFFF' }
            };
            bondRow.getCell(3).alignment = { horizontal: 'center' };
            bondRow.getCell(3).numFmt = this.getCurrencyFormat();
            bondRow.getCell(3).border = {
                top: { style: 'thin', color: { argb: 'FF000000' } },
                left: { style: 'thin', color: { argb: 'FF000000' } },
                bottom: { style: 'thin', color: { argb: 'FF000000' } },
                right: { style: 'thin', color: { argb: 'FF000000' } }
            };
        }

        // Add TOTAL ORDER row - dynamically positioned
        const totalRow = worksheet.getRow(19);
        totalRow.getCell(2).value = `TOTAL ORDER, ${this.getCurrencyCode()}`;
        // Build dynamic SUM formula based on which rows are present
        let sumFormula = '=';
        if (hasProvisionsData && hasBondData && separateFreshProvisions) {
            sumFormula = '=SUM(C14:C16)'; // All three rows (provisions, fresh provisions, bond)
        } else if (hasProvisionsData && hasBondData && !separateFreshProvisions) {
            sumFormula = '=SUM(C14:C15)'; // Provisions (includes fresh) and bond
        } else if (hasProvisionsData && !hasBondData && separateFreshProvisions) {
            sumFormula = '=SUM(C14:C15)'; // Only provisions and fresh provisions
        } else if (hasProvisionsData && !hasBondData && !separateFreshProvisions) {
            sumFormula = '=C14'; // Only provisions (includes fresh)
        } else if (!hasProvisionsData && hasBondData) {
            sumFormula = '=C14'; // Only bond
        } else {
            sumFormula = '=0'; // No data
        }
        totalRow.getCell(3).value = { formula: sumFormula };

        // Style TOTAL ORDER row - no background, black text
        totalRow.getCell(2).font = {
            name: 'Cambria',
            bold: true,
            size: 16,
            color: { argb: 'FF000000' }
        };
        totalRow.getCell(3).font = {
            name: 'Cambria',
            bold: true,
            size: 16,
            color: { argb: 'FF000000' }
        };
        totalRow.getCell(3).alignment = { horizontal: 'center' };
        totalRow.getCell(3).numFmt = this.getCurrencyFormat();
    }

    private createItemsSheet(
        workbook: ExcelJS.Workbook,
        sheetName: string,
        tabColorArgb: string,
        rowsData: ProcessedDataRow[]
    ): void {
        const worksheet = workbook.addWorksheet(sheetName);
        worksheet.properties.tabColor = { argb: tabColorArgb };

        const thinBorder = {
            top: { style: 'thin' as const },
            left: { style: 'thin' as const },
            bottom: { style: 'thin' as const },
            right: { style: 'thin' as const }
        };

        const headerRow = worksheet.addRow(['Pos', 'Description', 'Remark', 'Unit', 'Qty', 'Price', 'Total']);
        headerRow.eachCell(cell => {
            cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
            cell.border = thinBorder;
        });

        const currencyFormat = this.getCurrencyFormat();
        let posCounter = 1;

        rowsData.forEach((item, index) => {
            const rowNumber = index + 2;

            if (this.isSectionHeading(item)) {
                const dataRow = worksheet.addRow(['', this.toUpperCellText(item.description), '', '', '', '', '']);
                worksheet.mergeCells(`B${rowNumber}:G${rowNumber}`);
                const descCell = worksheet.getCell(`B${rowNumber}`);
                descCell.font = { name: 'Cambria', size: 11, bold: true };
                descCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
                dataRow.eachCell(cell => {
                    cell.border = thinBorder;
                });
                return;
            }

            const dataRow = worksheet.addRow([
                (posCounter++).toString(),
                this.toUpperCellText(item.description),
                this.toUpperCellText(item.remarks || '-'),
                this.toUpperCellText(item.unit),
                0,
                this.roundToTwoDecimals(item.price),
                ''
            ]);

            const priceCell = worksheet.getCell(`F${rowNumber}`);
            priceCell.numFmt = currencyFormat;

            const totalCell = worksheet.getCell(`G${rowNumber}`);
            totalCell.value = { formula: `=F${rowNumber}*E${rowNumber}` };
            totalCell.numFmt = currencyFormat;

            dataRow.eachCell(cell => {
                cell.border = thinBorder;
                cell.alignment = { vertical: 'middle' };
            });

            worksheet.getCell(`B${rowNumber}`).alignment = { vertical: 'middle', wrapText: true };
            worksheet.getCell(`C${rowNumber}`).alignment = { vertical: 'middle', wrapText: true };
        });

        worksheet.getColumn(1).width = 8;
        worksheet.getColumn(2).width = 40;
        worksheet.getColumn(3).width = 20;
        worksheet.getColumn(4).width = 8;
        worksheet.getColumn(5).width = 8;
        worksheet.getColumn(6).width = 12;
        worksheet.getColumn(7).width = 12;

        const lastDataRow = rowsData.length + 1;
        const totalRowNumber = lastDataRow + 2;

        const totalLabelCell = worksheet.getCell(`F${totalRowNumber}`);
        totalLabelCell.value = `TOTAL ${this.getCurrencyCode()}`;
        totalLabelCell.font = { bold: true };
        totalLabelCell.alignment = { horizontal: 'left' };

        const totalValueCell = worksheet.getCell(`G${totalRowNumber}`);
        totalValueCell.value = rowsData.length > 0 ? { formula: `=SUM(G2:G${lastDataRow})` } : 0;
        totalValueCell.numFmt = currencyFormat;
        totalValueCell.font = { bold: true };
        totalValueCell.alignment = { horizontal: 'right' };
    }

    private isProvisionItem(item: ProcessedDataRow): boolean {
        // Data uploaded via "Provisions" dropzone should go in "PROVISIONS" Excel tab
        return item.category === 'Provisions';
    }

    private isFreshProvisionItem(item: ProcessedDataRow): boolean {
        // Data uploaded via "Provisions" dropzone AND has 
        // "Description" containing a word from FRESH_PROVISIONS_LIST 
        // but NOT from NOT_FRESH should go in "FRESH PROVISIONS" Excel tab
        if (item.category !== 'Provisions') {
            return false;
        }

        const desc = item.description.toUpperCase();
        const hasFreshProvisionKeyword = FRESH_PROVISIONS_LIST
            .some((keyword: string) => desc.includes(keyword));
        const hasNotFreshKeyword = NOT_FRESH
            .some((keyword: string) => desc.includes(keyword));

        return hasFreshProvisionKeyword && !hasNotFreshKeyword;
    }

    private isBondItem(item: ProcessedDataRow): boolean {
        // Data uploaded via "Bonded" dropzone should go in "BOND" Excel tab
        return item.category === 'Bonded';
    }

    private hasProvisionsData(): boolean {
        // Check if there are any provisions items with valid prices
        const validData = this.getValidPriceRecords();
        return validData.some(item => this.isProvisionItem(item));
    }

    private hasBondData(): boolean {
        // Check if there are any bond items with valid prices
        const validData = this.getValidPriceRecords();
        return validData.some(item => this.isBondItem(item));
    }

    private getCurrencyFormat(): string {
        const symbol = this.selectedCurrency
            ? CURRENCY_SYMBOL_MAP[this.selectedCurrency as CurrencyCode] || '$'
            : '$';
        return getCurrencyExcelFormat(symbol);
    }

    private getCurrencyCode(): string {
        // Return currency code for labels
        return this.selectedCurrency || 'USD';
    }

    private roundToTwoDecimals(value: number): number {
        // Round number to 2 decimal places
        return Math.round(value * 100) / 100;
    }

    updateExportFileName(): void {
        // Update filename when company or data changes
        this.exportFileName = this.generateDefaultFileName();
    }

    private generateDefaultFileName(): string {
        // Start with company prefix
        let companyPrefix = '';
        if (this.selectedCompany === 'Hi Marine') {
            companyPrefix = 'Hi Marine Company Price List ';
        } else {
            companyPrefix = 'EOS Supply Price List ';
        }

        let fileName = companyPrefix;

        // Determine category part based on data
        const hasProvisions = this.processedData.some(item =>
            item.category === 'Provisions' && this.isPriceValid(item.price)
        );
        const hasBonded = this.processedData.some(item =>
            item.category === 'Bonded' && this.isPriceValid(item.price)
        );

        // Build category suffix
        let categorySuffix = '';
        if (hasProvisions && hasBonded) {
            categorySuffix = 'Provisions&Bond';
        } else if (hasBonded) {
            categorySuffix = 'Bond';
        } else if (hasProvisions) {
            categorySuffix = 'Provisions';
        } else {
            // Default if no data
            categorySuffix = 'Provisions';
        }

        fileName += categorySuffix;

        // Add country at the end if selected
        if (this.selectedCountry && this.selectedCountry.trim() !== '') {
            fileName += ' ' + this.selectedCountry;
        }

        // Don't add file extension here - it will be added in the template and export

        return fileName;
    }

    onCompanyChange(): void {
        // Update filename when company selection changes
        this.updateExportFileName();
    }

    onCountryChange(): void {
        // Update filename when country selection changes
        this.updateExportFileName();
    }

    getDefaultFileName(): string {
        // Public method to access default filename in template
        return this.generateDefaultFileName();
    }

}
