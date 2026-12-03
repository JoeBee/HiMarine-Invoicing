const LONG_MONTHS = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
] as const;

const SHORT_MONTHS = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sept', 'Oct', 'Nov', 'Dec'
] as const;

/**
 * Returns today's date in local time as YYYY-MM-DD (avoids UTC date drift).
 */
export function getLocalTodayIsoDate(now: Date = new Date()): string {
    const year = now.getFullYear();
    const month = String(now.getMonth() + 1).padStart(2, '0');
    const day = String(now.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
}

/**
 * Parses a YYYY-MM-DD date string as local midnight instead of UTC midnight.
 * Falls back to standard Date parsing for non-ISO strings.
 */
export function parseLocalIsoDate(dateString: string): Date | null {
    if (!dateString) {
        return null;
    }
    const isoMatch = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateString.trim());
    if (isoMatch) {
        const year = Number(isoMatch[1]);
        const monthIndex = Number(isoMatch[2]) - 1;
        const day = Number(isoMatch[3]);
        const localDate = new Date(year, monthIndex, day);
        return Number.isNaN(localDate.getTime()) ? null : localDate;
    }
    const parsed = new Date(dateString);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
}

/**
 * Formats a YYYY-MM-DD string as "January 05, 2026" without timezone shift.
 */
export function formatDateAsLongText(dateString: string): string {
    const date = parseLocalIsoDate(dateString);
    if (!date) {
        return '';
    }
    const month = LONG_MONTHS[date.getMonth()];
    const day = String(date.getDate()).padStart(2, '0');
    return `${month} ${day}, ${date.getFullYear()}`;
}

/**
 * Formats a YYYY-MM-DD string as "5-Jan-2026" without timezone shift.
 */
export function formatDateForFilename(dateString: string): string {
    const date = parseLocalIsoDate(dateString);
    if (!date) {
        return '';
    }
    const month = SHORT_MONTHS[date.getMonth()];
    return `${date.getDate()}-${month}-${date.getFullYear()}`;
}
