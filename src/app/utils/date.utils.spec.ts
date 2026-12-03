import { describe, it, expect } from 'vitest';
import {
    formatDateAsLongText,
    formatDateForFilename,
    getLocalTodayIsoDate,
    parseLocalIsoDate
} from './date.utils';

describe('date.utils', () => {
    it('parses ISO dates in local time without off-by-one UTC shift', () => {
        const parsed = parseLocalIsoDate('2026-01-01');
        expect(parsed).not.toBeNull();
        expect(parsed!.getFullYear()).toBe(2026);
        expect(parsed!.getMonth()).toBe(0);
        expect(parsed!.getDate()).toBe(1);
    });

    it('formats invoice display and filename dates accurately', () => {
        expect(formatDateAsLongText('2026-12-02')).toBe('December 02, 2026');
        expect(formatDateForFilename('2026-09-05')).toBe('5-Sept-2026');
        expect(formatDateAsLongText('')).toBe('');
    });

    it('returns local YYYY-MM-DD for getLocalTodayIsoDate', () => {
        const sample = new Date(2026, 4, 9, 23, 55, 0);
        expect(getLocalTodayIsoDate(sample)).toBe('2026-05-09');
    });
});
