import { describe, it, expect, vi, afterEach } from 'vitest';
import * as ExcelJS from 'exceljs';
import { buildInvoiceStyleWorkbook } from './invoice-workbook-builder';
import { COMPANY_BANK_PRESETS } from '../constants/company-bank.constants';

describe('invoice-workbook-builder', () => {
    afterEach(() => {
        vi.restoreAllMocks();
    });

    it('builds a valid Excel invoice workbook with formulas, pageBreakPreview, and local date formatting', async () => {
        // Node environment has no browser Image/asset server; return 404 cleanly so header/footer image fetch is skipped without noisy stderr
        vi.spyOn(globalThis, 'fetch').mockResolvedValue(new Response(null, { status: 404 }));
        vi.spyOn(console, 'warn').mockImplementation(() => {});
        const result = await buildInvoiceStyleWorkbook({
            selectedBank: 'EOS',
            primaryCurrency: '€',
            showUSD: true,
            exchangeRate: 1.08,
            data: {
                ...COMPANY_BANK_PRESETS.EOS,
                vesselName: 'MV TEST VESSEL',
                vesselName2: '',
                vesselAddress: '123 Port Way',
                vesselAddress2: '',
                vesselCity: 'Rotterdam',
                vesselCountry: 'Netherlands',
                invoiceNumber: 'INV-1001',
                invoiceDate: '2026-12-02',
                vessel: 'MV TEST VESSEL',
                country: 'Netherlands',
                port: 'Rotterdam',
                category: 'Provisions',
                invoiceDue: '30 DAYS',
                discountPercent: 10,
                deliveryFee: 50,
                portFee: 0,
                agencyFee: 0,
                transportCustomsLaunchFees: 0,
                launchFee: 0,
                items: [
                    {
                        pos: 1,
                        description: 'Fresh Apples',
                        remark: 'Grade A',
                        unit: 'KG',
                        qty: 10,
                        price: 2.5,
                        total: 25,
                        currency: '€'
                    }
                ]
            }
        });

        expect(result.fileName).toContain('EOS_Invoice_INV-1001');
        expect(result.fileName.endsWith('.xlsx')).toBe(true);
        expect(result.blob.size).toBeGreaterThan(0);

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(await result.blob.arrayBuffer());
        const sheet = workbook.getWorksheet('Invoice');
        expect(sheet).toBeDefined();
        expect(sheet!.views[0]?.style).toBe('pageBreakPreview');

        // Confirm local date rendered as December 02, 2026 (no UTC off-by-one shift)
        const allValues: string[] = [];
        sheet!.eachRow(row => {
            row.eachCell(cell => {
                if (typeof cell.value === 'string') {
                    allValues.push(cell.value);
                }
            });
        });
        expect(allValues).toContain('December 02, 2026');
        expect(allValues).toContain('FRESH APPLES');
        expect(allValues).toContain('TOTAL USD');
    });
});
