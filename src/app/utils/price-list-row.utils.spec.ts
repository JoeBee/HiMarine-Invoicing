import { describe, it, expect } from 'vitest';
import {
    PriceListRowLike,
    getInvalidPriceRecords,
    getValidPriceRecords,
    isInvalidRow,
    isPriceValid,
    isSectionHeading
} from './price-list-row.utils';

describe('price-list-row.utils', () => {
    it('identifies 1-word, 2-word, and multi-word Bonded section headings', () => {
        const headings: PriceListRowLike[] = [
            { description: 'BEER', price: NaN, unit: '', remarks: '' },
            { description: 'SPIRITS', price: NaN, unit: '', remarks: '' },
            { description: 'CIGARETTES', price: NaN, unit: '', remarks: '' },
            { description: 'SOFT DRINKS', price: NaN, unit: '', remarks: '' },
            { description: 'MINERAL WATER', price: NaN, unit: '   ', remarks: '  ' },
            { description: 'BEER & SOFT DRINKS', price: NaN, unit: '', remarks: '' }
        ];

        for (const row of headings) {
            expect(isInvalidRow(row)).toBe(false);
            expect(isSectionHeading(row)).toBe(true);
        }

        expect(getValidPriceRecords(headings)).toHaveLength(headings.length);
        expect(getInvalidPriceRecords(headings)).toHaveLength(0);
    });

    it('still filters out footer and email rows', () => {
        const footers: PriceListRowLike[] = [
            { description: 'DIRECTOR', price: NaN, unit: '', remarks: '' },
            { description: 'Master', price: NaN, unit: '', remarks: '' },
            { description: 'NB: Email orders@supplier.com', price: NaN, unit: '', remarks: '' },
            { description: 'office@supplier.com', price: NaN, unit: '', remarks: '' },
            { description: '   ', price: NaN, unit: '', remarks: '' }
        ];

        for (const row of footers) {
            expect(isInvalidRow(row)).toBe(true);
            expect(isSectionHeading(row)).toBe(false);
        }

        expect(getValidPriceRecords(footers)).toHaveLength(0);
        expect(getInvalidPriceRecords(footers)).toHaveLength(0);
    });

    it('keeps valid priced rows and separates unpriced items with unit/remarks into invalid price records', () => {
        const rows: PriceListRowLike[] = [
            { description: 'BEER', price: NaN, unit: '', remarks: '' },
            { description: 'Heineken 24x330ml', price: 18.5, unit: 'CS', remarks: 'CAN' },
            { description: 'Corona 24x330ml', price: NaN, unit: 'CS', remarks: 'POA' },
            { description: 'SOFT DRINKS', price: NaN, unit: '', remarks: '' },
            { description: 'Coca Cola 24x330ml', price: 12.0, unit: 'CS', remarks: '' },
            { description: 'DIRECTOR', price: NaN, unit: '', remarks: '' }
        ];

        expect(isPriceValid(18.5)).toBe(true);
        expect(isPriceValid(NaN)).toBe(false);

        const valid = getValidPriceRecords(rows);
        expect(valid.map(r => r.description)).toEqual([
            'BEER',
            'Heineken 24x330ml',
            'SOFT DRINKS',
            'Coca Cola 24x330ml'
        ]);

        const invalid = getInvalidPriceRecords(rows);
        expect(invalid.map(r => r.description)).toEqual(['Corona 24x330ml']);
    });
});
