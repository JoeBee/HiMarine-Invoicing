export function downloadBlob(blob: Blob, fileName: string): void {
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = fileName;
    anchor.style.display = 'none';
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function openFileInNewTab(file: File): void {
    const url = URL.createObjectURL(file);
    window.open(url, '_blank', 'noopener,noreferrer');
    setTimeout(() => URL.revokeObjectURL(url), 5000);
}

export function sanitizeFileName(name: string): string {
    return name.replace(/[<>:"/\\|?*]/g, '_');
}

export function isValidCellReference(value: string): boolean {
    return /^[A-Z]{1,3}[1-9][0-9]*$/.test((value || '').trim().toUpperCase());
}

/**
 * Precomputed A1..H20 cell options (avoids re-allocating 160 strings on every Angular CD cycle).
 */
export const TOP_LEFT_CELL_OPTIONS: readonly string[] = (() => {
    const columns = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];
    const options: string[] = [];
    for (let row = 1; row <= 20; row++) {
        for (const col of columns) {
            options.push(`${col}${row}`);
        }
    }
    return options;
})();
