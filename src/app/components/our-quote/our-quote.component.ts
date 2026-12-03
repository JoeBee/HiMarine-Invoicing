import { Component, OnInit, inject } from '@angular/core';
import { CommonModule, CurrencyPipe } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { ProposalTable, RfqData, RfqStateService } from '../../services/rfq-state.service';
import { CURRENCY_OPTIONS, CurrencyCode, parseNumericValue } from '../../utils/currency.utils';

@Component({
    selector: 'app-our-quote',
    standalone: true,
    imports: [CommonModule, FormsModule],
    templateUrl: './our-quote.component.html',
    styleUrl: './our-quote.component.scss',
    providers: [CurrencyPipe]
})
export class OurQuoteComponent implements OnInit {
    readonly rfqState = inject(RfqStateService);
    private readonly currencyPipe = inject(CurrencyPipe);

    public rfqData: RfqData;
    exportFileName = '';
    readonly currencyOptions = CURRENCY_OPTIONS;

    constructor() {
        this.rfqData = this.rfqState.rfqData;
        this.exportFileName = this.rfqState.getProposalExportFileName();
    }

    ngOnInit(): void {
        if (this.exportFileName) {
            this.onExportFileNameChange();
        } else {
            this.updateExportFileName();
        }
    }

    get selectedCompany(): ('HI US' | 'HI UK' | 'EOS') | null {
        return this.rfqState.selectedCompany;
    }

    set selectedCompany(value: ('HI US' | 'HI UK' | 'EOS') | null) {
        if (this.rfqState.selectedCompany === value) {
            return;
        }
        if (value) {
            this.onCompanyChange(value);
        } else {
            this.rfqState.selectedCompany = null;
        }
    }

    get selectedCurrency(): CurrencyCode | null {
        return this.rfqState.selectedCurrency;
    }

    set selectedCurrency(value: CurrencyCode | null) {
        if (this.rfqState.selectedCurrency === value) {
            return;
        }
        this.rfqState.setSelectedCurrency(value);
    }

    get isProcessing(): boolean {
        return this.rfqState.isProcessing;
    }

    get errorMessage(): string {
        return this.rfqState.errorMessage;
    }

    get countries(): string[] {
        return this.rfqState.countries;
    }

    get availablePorts(): string[] {
        return this.rfqState.availablePorts;
    }

    onExportFileNameChange(): void {
        this.rfqState.setProposalExportFileName(this.exportFileName);
    }

    onCompanyChange(company: 'HI US' | 'HI UK' | 'EOS'): void {
        this.rfqState.onCompanyChange(company);
        this.updateExportFileName();
    }

    onCountryChange(): void {
        this.rfqState.onCountryChange();
        this.updateExportFileName();
    }

    createRFQs(): void {
        void this.rfqState.createRFQs();
    }

    onProposalDetailChange(): void {
        this.updateExportFileName();
    }

    onTableCategoryChange(table: ProposalTable): void {
        this.rfqState.updateTableCategory(table.fileName, table.tabName, table.category);
    }

    get proposalTables(): ProposalTable[] {
        return this.rfqState.proposalTables;
    }

    get proposalTableCount(): number {
        return this.proposalTables.length;
    }

    formatCurrency(value?: string | number | null): string {
        const numericValue = parseNumericValue(value);
        if (numericValue === null) {
            return typeof value === 'string' ? value : '';
        }

        if (!this.selectedCurrency) {
            return numericValue.toFixed(2);
        }

        return this.currencyPipe.transform(
            numericValue,
            this.selectedCurrency,
            'symbol',
            '1.2-2'
        ) ?? numericValue.toFixed(2);
    }

    private updateExportFileName(): void {
        const parts: string[] = [];

        const companyLabel = this.getCompanyLabel(this.selectedCompany);
        if (companyLabel) {
            parts.push(companyLabel);
        }

        const vesselSegment = this.rfqData.vessel?.trim();
        if (vesselSegment) {
            parts.push(vesselSegment);
        }

        const portSegment = this.rfqData.port?.trim();
        if (portSegment) {
            parts.push(portSegment);
        }

        parts.push('<category>');

        this.exportFileName = parts.filter(Boolean).join(' ');
        this.rfqState.setProposalExportFileName(this.exportFileName);
    }

    private getCompanyLabel(company: ('HI US' | 'HI UK' | 'EOS') | null): string {
        switch (company) {
            case 'HI US':
            case 'HI UK':
                return 'Hi Marine';
            case 'EOS':
                return 'EOS Supply';
            default:
                return '';
        }
    }
}
