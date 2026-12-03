import { describe, it, expect } from 'vitest';
import { TOP_LEFT_CELL_OPTIONS, isValidCellReference, sanitizeFileName } from './file.utils';

describe('file.utils', () => {
    it('validates Excel cell references and rejects partial inputs like "A"', () => {
        expect(isValidCellReference('A1')).toBe(true);
        expect(isValidCellReference('b16')).toBe(true);
        expect(isValidCellReference('AA100')).toBe(true);
        expect(isValidCellReference('A')).toBe(false);
        expect(isValidCellReference('A0')).toBe(false);
        expect(isValidCellReference('NOT FOUND')).toBe(false);
        expect(isValidCellReference('')).toBe(false);
    });

    it('sanitizes invalid filename characters', () => {
        expect(sanitizeFileName('Inv: 123 / <Bond>?*')).toBe('Inv_ 123 _ _Bond___');
    });

    it('precomputes 160 A1..H20 cell options', () => {
        expect(TOP_LEFT_CELL_OPTIONS.length).toBe(160);
        expect(TOP_LEFT_CELL_OPTIONS[0]).toBe('A1');
        expect(TOP_LEFT_CELL_OPTIONS[TOP_LEFT_CELL_OPTIONS.length - 1]).toBe('H20');
    });
});
