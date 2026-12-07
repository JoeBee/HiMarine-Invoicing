import { describe, it, expect } from 'vitest';
import { firstValueFrom } from 'rxjs';
import * as XLSX from 'xlsx';
import { DataService } from './data.service';
import { getValidPriceRecords, isSectionHeading } from '../utils/price-list-row.utils';

function createWorkbookFile(
    rows: (string | number | null)[][],
    merges?: XLSX.Range[],
    fileName = 'bonded-supplier.xlsx'
): File {
    const worksheet = XLSX.utils.aoa_to_sheet(rows);
    if (merges) {
        worksheet['!merges'] = merges;
    }
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Bonded');
    const bytes = XLSX.write(workbook, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    return new File([bytes], fileName, {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
}

describe('DataService bonded section parsing', () => {
    it('extracts 1-2 word, numeric-zero-price, merged-column-A, and blank-separated section headings', async () => {
        const sheetRows: (string | number | null)[][] = [
            ['Code', 'Description', 'Unit', 'Remarks', 'Price'],
            ['', 'BEER', '', '', ''],
            ['B01', 'Heineken 24x330ml', 'CS', 'Can', 18],
            ['', 'SOFT DRINKS', '   ', ' ', ''],
            ['S01', 'Coca Cola 24x330ml', 'CS', 'Can', 10.8],
            ['', 'SPIRITS', '', '', 0],
            ['L01', 'Johnnie Walker Red 1L', 'BTL', '', 22.5],
            ['CIGARETTES', null, null, null, null], // Merged across A8:E8
            ['C01', 'Marlboro Red', 'CTN', '200s', 45],
            ['TOILETRIES', null, null, null, null], // Unmerged in Column A followed by a blank separator row
            [null, null, null, null, null],
            ['T01', 'Colgate Toothpaste', 'PCS', '', 2.7],
            ['', 'DIRECTOR', '', '', ''],
            [null, null, null, null, null],
            ['', 'office@supplier.com', '', '', '']
        ];

        const merges: XLSX.Range[] = [
            { s: { r: 7, c: 0 }, e: { r: 7, c: 4 } }
        ];

        const file = createWorkbookFile(sheetRows, merges);
        const service = new DataService();

        await service.addSupplierFiles([file], 'Bonded');
        await service.processSupplierFiles();

        const [fileInfo] = await firstValueFrom(service.supplierFiles$);
        const extracted = service.getProcessedData();

        expect(fileInfo.category).toBe('Bonded');
        expect(fileInfo.rowCount).toBe(extracted.length);

        const validRows = getValidPriceRecords(extracted);
        const detectedHeadings = validRows.filter(isSectionHeading).map(r => r.description);
        const detectedItems = validRows.filter(r => !isSectionHeading(r)).map(r => r.description);

        expect(detectedHeadings).toEqual([
            'BEER',
            'SOFT DRINKS',
            'SPIRITS',
            'CIGARETTES',
            'TOILETRIES'
        ]);
        expect(detectedItems).toEqual([
            'Heineken 24x330ml',
            'Coca Cola 24x330ml',
            'Johnnie Walker Red 1L',
            'Marlboro Red',
            'Colgate Toothpaste'
        ]);
    });
});
