import { Component, OnInit, DestroyRef, inject } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { HttpClient } from '@angular/common/http';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import { DataService, ProcessedDataRow, ExcelProcessedData, ExcelItemData } from '../../services/data.service';
import { LoggingService } from '../../services/logging.service';
import { buildInvoiceStyleWorkbook, InvoiceWorkbookOptions } from '../../utils/invoice-workbook-builder';
import { COUNTRIES, COUNTRY_PORTS } from '../../constants/countries.constants';
import { COMPANY_BANK_PRESETS, EMPTY_COMPANY_BANK_DETAILS } from '../../constants/company-bank.constants';
import {
    CURRENCY_OPTIONS,
    DEFAULT_USD_EXCHANGE_RATES,
    getCurrencyLabel,
    mapSymbolToCurrencyCode
} from '../../utils/currency.utils';
import { formatDateForFilename, getLocalTodayIsoDate } from '../../utils/date.utils';
import { downloadBlob } from '../../utils/file.utils';

interface InvoiceItem {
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

interface ImoMapping {
    imo: string;
    vessel: string;
    vesselName: string;
    vesselName2?: string;
    vesselAddress: string;
    vesselAddress2?: string;
    vesselCity: string;
    vesselCountry: string;
}

interface InvoiceData {
    imo: string;
    invoiceNumber: string;
    invoiceDate: string;
    vessel: string;
    country: string;
    port: string;
    category: string;
    invoiceDue: string;
    items: InvoiceItem[];
    totalGBP: number;
    deliveryFee: number;
    grandTotal: number;
    ourCompanyName: string;
    ourCompanyAddress: string;
    ourCompanyAddress2: string;
    ourCompanyCity: string;
    ourCompanyCountry: string;
    ourCompanyPhone: string;
    ourCompanyEmail: string;
    vesselName: string;
    vesselName2: string;
    vesselAddress: string;
    vesselAddress2: string;
    vesselCity: string;
    vesselCountry: string;
    bankName: string;
    bankAddress: string;
    iban: string;
    swiftCode: string;
    accountTitle: string;
    accountNumber: string;
    sortCode: string;
    achRouting?: string;
    intermediaryBic?: string;
    portFee: number;
    agencyFee: number;
    transportCustomsLaunchFees: number;
    launchFee: number;
    discountPercent: number;
    exportFileName?: string;
}

@Component({
    selector: 'app-invoice',
    standalone: true,
    imports: [CommonModule, FormsModule],
    templateUrl: './invoice.component.html',
    styleUrl: './invoice.component.scss'
})
export class InvoiceComponent implements OnInit {
    private readonly dataService = inject(DataService);
    private readonly loggingService = inject(LoggingService);
    private readonly http = inject(HttpClient);
    private readonly destroyRef = inject(DestroyRef);

    selectedBank = '';
    primaryCurrency = '';
    selectedCurrency: string | null = null;
    splitFileMode = false; // false = "Split invoices" (default), true = "One invoice"
    showUSD = false;
    exchangeRate = 1;

    readonly currencyOptions = CURRENCY_OPTIONS;
    countries = COUNTRIES;
    availablePorts: string[] = [];
    countryPorts: { [key: string]: string[] } = COUNTRY_PORTS;
    imoMappings: ImoMapping[] = [];
    availableImos: string[] = [];

    invoiceData: InvoiceData = {
        imo: '',
        invoiceNumber: 'Invoice ',
        invoiceDate: getLocalTodayIsoDate(),
        vessel: '',
        country: '',
        port: '',
        category: '',
        invoiceDue: '',
        items: [],
        totalGBP: 0,
        deliveryFee: 0,
        grandTotal: 0,
        ...EMPTY_COMPANY_BANK_DETAILS,
        vesselName: '',
        vesselName2: '',
        vesselAddress: '',
        vesselAddress2: '',
        vesselCity: '',
        vesselCountry: '',
        portFee: 0,
        agencyFee: 0,
        transportCustomsLaunchFees: 0,
        launchFee: 0,
        discountPercent: 0,
        exportFileName: ''
    };

    ngOnInit(): void {
        this.loadImoMappings();
        this.selectedCurrency = null;
        this.primaryCurrency = '';

        this.dataService.excelData$
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe(data => {
                if (data) {
                    this.convertExcelDataToInvoiceItems(data);
                    this.loggingService.logDataProcessing('invoice_data_updated', {
                        totalItems: this.invoiceData.items.length,
                        totalAmount: this.invoiceData.totalGBP,
                        finalAmount: this.invoiceData.grandTotal
                    }, 'InvoiceComponent');
                } else {
                    this.selectedCurrency = null;
                    this.primaryCurrency = '';
                    this.invoiceData.items = [];
                }
            });

        this.dataService.processedData$
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe(data => {
                if (!this.dataService.getExcelData()) {
                    if (data && data.length > 0) {
                        this.convertToInvoiceItems(data);
                    } else {
                        this.selectedCurrency = null;
                        this.primaryCurrency = '';
                        this.invoiceData.items = [];
                    }
                }
            });
    }

    private generateAutoFileName(): void {
        const parts: string[] = [];

        const invNum = (this.invoiceData.invoiceNumber || '').trim();
        if (!invNum.toLowerCase().startsWith('invoice')) {
            parts.push('Invoice');
        }
        if (invNum) {
            parts.push(invNum);
        }
        if (this.invoiceData.invoiceDate) {
            const formattedDate = formatDateForFilename(this.invoiceData.invoiceDate);
            if (formattedDate) {
                parts.push(formattedDate);
            }
        }
        if (this.invoiceData.vessel) {
            parts.push(this.invoiceData.vessel);
        }
        if (this.invoiceData.country) {
            parts.push(this.invoiceData.country);
        }
        if (this.invoiceData.port) {
            parts.push(this.invoiceData.port);
        }
        if (this.invoiceData.category) {
            parts.push(this.invoiceData.category === 'Bonds and Provisions' ? '<Category>' : this.invoiceData.category);
        }
        if (this.invoiceData.invoiceDue) {
            parts.push(this.invoiceData.invoiceDue);
        }

        this.invoiceData.exportFileName = parts.join(' ');
    }

    onCountryChange(): void {
        this.invoiceData.port = '';
        this.availablePorts = this.invoiceData.country && this.countryPorts[this.invoiceData.country]
            ? this.countryPorts[this.invoiceData.country]
            : [];
        this.generateAutoFileName();
    }

    onInvoiceDetailChange(): void {
        this.generateAutoFileName();
    }

    private loadImoMappings(): void {
        this.http.get<ImoMapping[]>('/assets/constants/imo-mappings.json')
            .pipe(takeUntilDestroyed(this.destroyRef))
            .subscribe({
                next: (mappings) => {
                    this.imoMappings = mappings;
                    this.availableImos = mappings
                        .map(m => m.imo)
                        .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
                },
                error: (error) => {
                    this.loggingService.logError(error as Error, 'load_imo_mappings', 'InvoiceComponent');
                }
            });
    }

    onImoChange(): void {
        // Strip any non-numeric characters (covers paste as well as typing)
        this.invoiceData.imo = (this.invoiceData.imo || '').replace(/\D+/g, '');

        if (!this.invoiceData.imo || this.imoMappings.length === 0) {
            return;
        }

        const mapping = this.imoMappings.find(m => m.imo === this.invoiceData.imo);
        if (mapping) {
            this.invoiceData.vessel = mapping.vessel ?? '';
            this.invoiceData.vesselName = mapping.vesselName ?? '';
            this.invoiceData.vesselName2 = mapping.vesselName2 ?? '';
            this.invoiceData.vesselAddress = mapping.vesselAddress ?? '';
            this.invoiceData.vesselAddress2 = mapping.vesselAddress2 ?? '';
            this.invoiceData.vesselCity = mapping.vesselCity ?? '';
            this.invoiceData.vesselCountry = mapping.vesselCountry ?? '';
            this.onInvoiceDetailChange();
        }
    }

    clearImo(): void {
        this.invoiceData.imo = '';
    }

    onCompanySelectionChange(): void {
        // Only reset company & bank fields — preserve vessel/billing details!
        Object.assign(this.invoiceData, EMPTY_COMPANY_BANK_DETAILS);

        if (this.selectedBank === 'UK') {
            Object.assign(this.invoiceData, COMPANY_BANK_PRESETS.UK);
        } else if (this.selectedBank === 'US') {
            Object.assign(this.invoiceData, COMPANY_BANK_PRESETS.US);
        } else if (this.selectedBank === 'EOS') {
            Object.assign(this.invoiceData, COMPANY_BANK_PRESETS.EOS);
        }
    }

    onToggleChange(): void {
        this.loggingService.logUserAction('invoice_split_mode_toggled', {
            mode: this.splitFileMode ? 'One invoice' : 'Split invoices'
        }, 'InvoiceComponent');
    }

    private convertExcelDataToInvoiceItems(data: ExcelProcessedData): void {
        const allItems: ExcelItemData[] = [];

        // Prioritize standard tabs first, then include any other non-cover-sheet tabs
        const preferredOrder = ['PROVISIONS', 'FRESH PROVISIONS', 'BOND'];
        const processedKeys = new Set<string>();

        for (const tabName of preferredOrder) {
            const matchedKey = Object.keys(data).find(k => k.toUpperCase() === tabName);
            if (matchedKey && data[matchedKey]?.items) {
                allItems.push(...data[matchedKey].items);
                processedKeys.add(matchedKey);
            }
        }

        for (const [tabName, tabInfo] of Object.entries(data)) {
            if (!processedKeys.has(tabName) && tabName.toUpperCase() !== 'COVER SHEET' && tabInfo?.items) {
                allItems.push(...tabInfo.items);
            }
        }

        this.invoiceData.items = allItems.map((item, index) => ({
            pos: index + 1,
            description: item.description,
            remark: item.remark,
            unit: item.unit,
            qty: item.qty,
            price: item.price,
            total: item.total,
            tabName: item.tabName,
            currency: item.currency
        }));

        this.determineCategoryFromItems();
        this.detectPrimaryCurrency();
        this.calculateTotals();
    }

    private determineCategoryFromItems(): void {
        if (this.invoiceData.items.length === 0) {
            this.invoiceData.category = '';
            this.generateAutoFileName();
            return;
        }

        const uniqueTabs = new Set(this.invoiceData.items.map(item => item.tabName.toUpperCase()));
        const hasBond = uniqueTabs.has('BOND');
        const hasProvisions = uniqueTabs.has('PROVISIONS') || uniqueTabs.has('FRESH PROVISIONS');

        if (hasBond && !hasProvisions) {
            this.invoiceData.category = 'Bond';
        } else if (hasProvisions && !hasBond) {
            this.invoiceData.category = 'Provisions';
        } else if (hasBond && hasProvisions) {
            this.invoiceData.category = 'Bonds and Provisions';
        } else {
            this.invoiceData.category = '';
        }

        this.generateAutoFileName();
    }

    private detectPrimaryCurrency(): void {
        if (this.invoiceData.items.length === 0) {
            this.primaryCurrency = '';
            this.selectedCurrency = null;
            return;
        }

        const currencyCount: Record<string, number> = {};
        for (const item of this.invoiceData.items) {
            if (item.currency) {
                currencyCount[item.currency] = (currencyCount[item.currency] || 0) + 1;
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

        if (mostCommonCurrency) {
            this.primaryCurrency = mostCommonCurrency;
            this.selectedCurrency = mapSymbolToCurrencyCode(mostCommonCurrency);
            this.initializeExchangeRate(mostCommonCurrency);
        } else {
            this.primaryCurrency = '';
            this.selectedCurrency = null;
        }
    }

    onCurrencySelectionChange(): void {
        const option = this.currencyOptions.find(opt => opt.code === this.selectedCurrency);
        if (option) {
            this.primaryCurrency = option.symbol;
            this.initializeExchangeRate(this.primaryCurrency);
        }
    }

    getCurrencyLabel(currency: string): string {
        return getCurrencyLabel(currency);
    }

    convertToUSD(amount: number, fromCurrency: string): number {
        if (!fromCurrency || fromCurrency === '$') {
            return amount;
        }
        return amount * (this.exchangeRate || 1);
    }

    private initializeExchangeRate(currency: string): void {
        if (!currency || currency === '$') {
            this.exchangeRate = 1;
            return;
        }
        this.exchangeRate = DEFAULT_USD_EXCHANGE_RATES[currency] || 1;
    }

    getTotalUSD(): number {
        return this.convertToUSD(this.invoiceData.grandTotal, this.primaryCurrency);
    }

    private convertToInvoiceItems(data: ProcessedDataRow[]): void {
        const includedItems = data.filter(row => row.count > 0);
        this.invoiceData.items = includedItems.map((row, index) => ({
            pos: index + 1,
            description: row.description,
            remark: row.remarks || '',
            unit: row.unit || 'EACH',
            qty: row.count,
            price: row.price,
            total: row.count * row.price,
            tabName: 'LEGACY',
            currency: '£'
        }));

        this.determineCategoryFromItems();
        this.primaryCurrency = '£';
        this.selectedCurrency = 'GBP';
        this.calculateTotals();
    }

    calculateTotals(): void {
        this.invoiceData.totalGBP = this.invoiceData.items.reduce((sum, item) => sum + item.total, 0);
        const discountFactor = 1 - (this.invoiceData.discountPercent || 0) / 100;
        const discountedItemsTotal = this.invoiceData.totalGBP * discountFactor;

        const feesTotal =
            (this.invoiceData.deliveryFee || 0) +
            (this.invoiceData.portFee || 0) +
            (this.invoiceData.agencyFee || 0) +
            (this.invoiceData.transportCustomsLaunchFees || 0) +
            (this.invoiceData.launchFee || 0);

        this.invoiceData.grandTotal = discountedItemsTotal + feesTotal;
    }

    get isExportDisabled(): boolean {
        if (!this.selectedBank) return true;
        if (!this.invoiceData.items || this.invoiceData.items.length === 0) return true;
        if (!this.invoiceData.category || this.invoiceData.category === 'Blank') return true;
        if (!this.selectedCurrency) return true;
        return false;
    }

    async exportInvoiceToExcel(): Promise<void> {
        this.loggingService.logButtonClick('export_invoice_excel', 'InvoiceComponent', {
            totalItems: this.invoiceData.items.length,
            totalAmount: this.invoiceData.totalGBP,
            finalAmount: this.invoiceData.grandTotal
        });

        if (this.invoiceData.items.length === 0) {
            this.loggingService.logUserAction('excel_export_failed', { reason: 'no_items_in_invoice' }, 'InvoiceComponent');
            alert('No items in the invoice to export.');
            return;
        }

        try {
            if (!this.splitFileMode) {
                await this.exportSplitFiles();
            } else {
                await this.exportSingleInvoiceFile(this.invoiceData.items, this.invoiceData.category, false, true);
            }
        } catch (error) {
            this.loggingService.logError(error as Error, 'excel_export', 'InvoiceComponent');
            alert('An error occurred while exporting to Excel. Please try again.');
        }
    }

    private async exportSplitFiles(): Promise<void> {
        const bondedItems = this.invoiceData.items.filter(item => item.tabName.toUpperCase() === 'BOND');
        const provisionsItems = this.invoiceData.items.filter(item => {
            const tab = item.tabName.toUpperCase();
            return tab === 'PROVISIONS' || tab === 'FRESH PROVISIONS';
        });
        const otherItems = this.invoiceData.items.filter(item => {
            const tab = item.tabName.toUpperCase();
            return tab !== 'BOND' && tab !== 'PROVISIONS' && tab !== 'FRESH PROVISIONS';
        });

        // Fall back to a single combined export if items come from non-standard/legacy tabs
        if (bondedItems.length === 0 && provisionsItems.length === 0 && otherItems.length > 0) {
            await this.exportSingleInvoiceFile(otherItems, this.invoiceData.category, false, true);
            return;
        }

        const mergedProvisions = [...provisionsItems, ...otherItems];
        const hasBothCategories = bondedItems.length > 0 && mergedProvisions.length > 0;
        const provisionsShouldGetFees = mergedProvisions.length > 0;
        const bondShouldGetFees = bondedItems.length > 0 && mergedProvisions.length === 0;

        if (bondedItems.length > 0) {
            await this.exportSingleInvoiceFile(bondedItems, 'Bond', hasBothCategories, bondShouldGetFees);
        }
        if (mergedProvisions.length > 0) {
            await this.exportSingleInvoiceFile(mergedProvisions, 'Provisions', false, provisionsShouldGetFees);
        }

        const filesCreated = [bondedItems.length > 0, mergedProvisions.length > 0].filter(Boolean).length;
        this.loggingService.logExport('excel_invoice_exported_split', {
            filesCreated,
            bondedItems: bondedItems.length,
            provisionsItems: mergedProvisions.length
        }, 'InvoiceComponent');
    }

    private async exportSingleInvoiceFile(
        items: InvoiceItem[],
        categoryOverride?: string,
        appendAtoInvoiceNumber?: boolean,
        includeFees = true
    ): Promise<void> {
        const bank = this.selectedBank;
        if (bank !== 'US' && bank !== 'UK' && bank !== 'EOS') {
            this.loggingService.logError(new Error(`Invalid bank selection: ${bank}`), 'excel_export', 'InvoiceComponent');
            alert('Please select a company before exporting.');
            return;
        }

        const itemsSubtotal = items.reduce((sum, item) => sum + (item.total || 0), 0);
        const discountAmount = itemsSubtotal * (this.invoiceData.discountPercent || 0) / 100;
        const feesTotal = includeFees
            ? ((this.invoiceData.deliveryFee || 0) +
                (this.invoiceData.portFee || 0) +
                (this.invoiceData.agencyFee || 0) +
                (this.invoiceData.transportCustomsLaunchFees || 0) +
                (this.invoiceData.launchFee || 0))
            : 0;
        const categoryTotal = (itemsSubtotal - discountAmount) + feesTotal;
        const categoryToUse = categoryOverride || this.invoiceData.category;

        const options: InvoiceWorkbookOptions = {
            data: { ...this.invoiceData, items },
            selectedBank: bank,
            primaryCurrency: this.primaryCurrency,
            categoryOverride,
            appendAtoInvoiceNumber,
            includeFees,
            showUSD: this.showUSD,
            exchangeRate: this.exchangeRate
        };

        try {
            const { blob, fileName } = await buildInvoiceStyleWorkbook(options);
            downloadBlob(blob, fileName);

            this.loggingService.logExport('excel_invoice_exported', {
                fileName,
                fileSize: blob.size,
                itemsIncluded: items.length,
                totalAmount: categoryTotal,
                category: categoryToUse
            }, 'InvoiceComponent');
        } catch (error) {
            this.loggingService.logError(error as Error, 'excel_export', 'InvoiceComponent');
            alert('An error occurred while exporting to Excel. Please try again.');
        }
    }
}
