export interface PriceListRowLike {
    description: string;
    price: number;
    unit: string;
    remarks: string;
}

const INVALID_FOOTER_PATTERNS: readonly RegExp[] = [
    /^director$/i,
    /^master$/i,
    /@.*\.(com|net|org|edu|gov)/i,
    /^nb:\s*email/i,
    /^email/i
];

export function isPriceValid(price: unknown): boolean {
    return typeof price === 'number' && !Number.isNaN(price) && Number.isFinite(price);
}

export function isInvalidRow(row: PriceListRowLike): boolean {
    if (isPriceValid(row.price)) {
        return false;
    }

    const descLower = (row.description || '').toLowerCase().trim();
    if (!descLower) {
        return true;
    }

    return INVALID_FOOTER_PATTERNS.some(pattern => pattern.test(descLower));
}

export function isSectionHeading(row: PriceListRowLike): boolean {
    const desc = (row.description || '').trim();
    const unit = (row.unit || '').trim();
    const remarks = (row.remarks || '').trim();
    return Boolean(desc) && !isPriceValid(row.price) && !unit && !remarks && !isInvalidRow(row);
}

export function getValidPriceRecords<T extends PriceListRowLike>(rows: readonly T[]): T[] {
    return rows.filter(row => !isInvalidRow(row) && (isPriceValid(row.price) || isSectionHeading(row)));
}

export function getInvalidPriceRecords<T extends PriceListRowLike>(rows: readonly T[]): T[] {
    return rows.filter(row => !isInvalidRow(row) && !isPriceValid(row.price) && !isSectionHeading(row));
}
