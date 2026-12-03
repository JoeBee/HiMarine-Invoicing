export type CurrencyCode = 'GBP' | 'USD' | 'EUR' | 'AUD' | 'NZD' | 'CAD' | 'SGD';

export interface CurrencyOption {
    code: CurrencyCode;
    symbol: string;
    label: string;
}

export const CURRENCY_OPTIONS: readonly CurrencyOption[] = [
    { code: 'GBP', symbol: '£', label: 'GBP (£)' },
    { code: 'EUR', symbol: '€', label: 'EUR (€)' },
    { code: 'AUD', symbol: 'A$', label: 'AUD (A$)' },
    { code: 'NZD', symbol: 'NZ$', label: 'NZD (NZ$)' },
    { code: 'USD', symbol: '$', label: 'USD ($)' },
    { code: 'CAD', symbol: 'C$', label: 'CAD (C$)' },
    { code: 'SGD', symbol: 'S$', label: 'SGD (S$)' }
];

export const CURRENCY_SYMBOL_MAP: Record<CurrencyCode, string> = {
    GBP: '£',
    USD: '$',
    EUR: '€',
    AUD: 'A$',
    NZD: 'NZ$',
    CAD: 'C$',
    SGD: 'S$'
};

export const SYMBOL_TO_CURRENCY_CODE: Record<string, CurrencyCode> = {
    '£': 'GBP',
    '€': 'EUR',
    'A$': 'AUD',
    'NZ$': 'NZD',
    '$': 'USD',
    'C$': 'CAD',
    'S$': 'SGD'
};

export const DEFAULT_USD_EXCHANGE_RATES: Record<string, number> = {
    '£': 1.27,
    '€': 1.08,
    'A$': 0.66,
    'NZ$': 0.61,
    'C$': 0.73,
    'S$': 0.74
};

export function getCurrencyLabel(currency: string): string {
    if (!currency) {
        return '';
    }
    const clean = currency.trim();
    if (SYMBOL_TO_CURRENCY_CODE[clean]) {
        return SYMBOL_TO_CURRENCY_CODE[clean];
    }
    const upper = clean.toUpperCase();
    for (const opt of CURRENCY_OPTIONS) {
        if (upper.includes(opt.code)) {
            return opt.code;
        }
    }
    return 'GBP';
}

export function mapSymbolToCurrencyCode(symbol: string): CurrencyCode {
    const clean = (symbol || '').trim();
    if (SYMBOL_TO_CURRENCY_CODE[clean]) {
        return SYMBOL_TO_CURRENCY_CODE[clean];
    }
    const found = CURRENCY_OPTIONS.find(opt => opt.label.includes(clean) || opt.code === clean.toUpperCase());
    return found ? found.code : 'GBP';
}

export function getCurrencyExcelFormat(currency: string): string {
    switch (currency) {
        case 'NZ$':
            return '"NZ$"#,##0.00';
        case 'A$':
            return '"A$"#,##0.00';
        case 'C$':
            return '"C$"#,##0.00';
        case 'S$':
            return '"S$"#,##0.00';
        case '€':
            return '€#,##0.00';
        case '$':
            return '$#,##0.00';
        case '£':
        default:
            return '£#,##0.00';
    }
}

export function detectCurrency(value: string): string | null {
    if (!value || typeof value !== 'string') {
        return null;
    }
    const str = value.trim();
    const upper = str.toUpperCase();

    if (upper.includes('NZ$') || upper.includes('NZD')) return 'NZ$';
    if (upper.includes('A$') || upper.includes('AUD')) return 'A$';
    if (upper.includes('C$') || upper.includes('CAD')) return 'C$';
    if (upper.includes('S$') || upper.includes('SGD')) return 'S$';
    if (str.includes('€') || upper.includes('EUR')) return '€';
    if (str.includes('£') || upper.includes('GBP')) return '£';
    if (str.includes('$') || upper.includes('USD')) return '$';

    return null;
}

export function parseNumericValue(value: string | number | null | undefined): number | null {
    if (value === undefined || value === null) {
        return null;
    }
    if (typeof value === 'number') {
        return Number.isFinite(value) ? value : null;
    }

    const trimmed = String(value).trim();
    if (!trimmed) {
        return null;
    }

    const cleaned = trimmed
        .replace(/NZ\$|A\$|C\$|S\$/gi, '')
        .replace(/[€£$,]/g, '')
        .replace(/\b(GBP|USD|EUR|NZD|AUD|CAD|SGD)\b/gi, '')
        .replace(/GBP|USD|EUR|NZD|AUD|CAD|SGD/gi, '')
        .trim();

    if (!cleaned) {
        return null;
    }

    const parsed = parseFloat(cleaned);
    return Number.isNaN(parsed) ? null : parsed;
}
