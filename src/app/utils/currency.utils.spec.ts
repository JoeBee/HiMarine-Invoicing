import { describe, it, expect } from 'vitest';
import {
    detectCurrency,
    getCurrencyExcelFormat,
    getCurrencyLabel,
    mapSymbolToCurrencyCode,
    parseNumericValue
} from './currency.utils';

describe('currency.utils', () => {
    it('detects all supported currency symbols and ISO codes', () => {
        expect(detectCurrency('NZ$ 12.50')).toBe('NZ$');
        expect(detectCurrency('12.50 NZD')).toBe('NZ$');
        expect(detectCurrency('A$45.00')).toBe('A$');
        expect(detectCurrency('AUD 45.00')).toBe('A$');
        expect(detectCurrency('C$10.00')).toBe('C$');
        expect(detectCurrency('CAD 10.00')).toBe('C$');
        expect(detectCurrency('S$88.20')).toBe('S$');
        expect(detectCurrency('SGD 88.20')).toBe('S$');
        expect(detectCurrency('€19.99')).toBe('€');
        expect(detectCurrency('EUR 19.99')).toBe('€');
        expect(detectCurrency('£5.00')).toBe('£');
        expect(detectCurrency('GBP 5.00')).toBe('£');
        expect(detectCurrency('$100.00')).toBe('$');
        expect(detectCurrency('USD 100.00')).toBe('$');
        expect(detectCurrency('42.00')).toBeNull();
    });

    it('parses numeric values across all supported currency prefixes including EUR and SGD', () => {
        expect(parseNumericValue(42.5)).toBe(42.5);
        expect(parseNumericValue('€ 1,234.56')).toBe(1234.56);
        expect(parseNumericValue('EUR 89.10')).toBe(89.1);
        expect(parseNumericValue('SGD 15.25')).toBe(15.25);
        expect(parseNumericValue('S$15.25')).toBe(15.25);
        expect(parseNumericValue('NZ$ 2,000.00')).toBe(2000);
        expect(parseNumericValue('GBP 12.34')).toBe(12.34);
        expect(parseNumericValue('')).toBeNull();
        expect(parseNumericValue(null)).toBeNull();
        expect(parseNumericValue(NaN)).toBeNull();
    });

    it('maps symbols to labels, codes, and Excel formats', () => {
        expect(getCurrencyLabel('S$')).toBe('SGD');
        expect(getCurrencyLabel('€')).toBe('EUR');
        expect(mapSymbolToCurrencyCode('NZ$')).toBe('NZD');
        expect(getCurrencyExcelFormat('S$')).toBe('"S$"#,##0.00');
        expect(getCurrencyExcelFormat('€')).toBe('€#,##0.00');
    });
});
