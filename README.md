# Hi Marine Invoicing

Angular 21 (LTS) standalone web application for processing maritime supplier and vessel Excel files, generating professional quotes, price lists, invoices, macro-enabled supplier comparison workbooks, and Firestore audit logs.

## Key Tabs

- **RFQ (`Captain's Request` / `Our Quote`)**: Upload captain request workbooks, map columns (including composite `Unit`/`Remark`), configure Hi Marine (US/UK) or EOS Supply branding, and export formatted `.xlsx` quotes.
- **Suppliers (`Supplier Docs` / `Price List`)**: Upload Bonded and Provisions supplier sheets, apply per-category markup divisors, filter/sort processed items, inspect invalid prices, and export multi-tab Price Lists (`COVER SHEET`, `PROVISIONS`, optional `FRESH PROVISIONS`, `BOND`).
- **Invoicing (`Captain's Order` / `Invoice`)**: Upload returned captain order workbooks, auto-fill vessel billing details via IMO mappings, configure company/currency/USD conversion/fees/discounts, and export split or combined `.xlsx` invoices.
- **Supplier Analysis (`Inputs` / `Analysis`)**: Group invoices with multiple supplier quotations, apply per-file discounts, highlight differences, and export macro-enabled `.xlsm` comparison workbooks (VBA UDF source preserved in `docs/vba/supplier-analysis-readable-color-udf.bas`).
- **History**: View, filter, paginate, and export Firestore application audit logs (protected by route guard).

## Requirements

- **Node.js**: `>= 22.12.0` (Node 22 LTS recommended)

## Local Development

```bash
npm install
npm start
```

App runs at `http://localhost:4200`.

## Build & Test

```bash
npm test          # Run Vitest unit tests
npm run build     # Production build -> dist/hi-marine-invoicing/browser/
```

## Deployment (Firebase)

```bash
npm run build
firebase deploy --only hosting
firebase deploy --only firestore:rules,functions
```

Windows shortcut for hosting deploy: `deploy.bat`  
Live site: `https://himarine-invoicing.web.app`

See [DEPLOYMENT.md](DEPLOYMENT.md) for full Firebase Hosting, Firestore rules, and 2nd-gen Node 22 Cloud Functions deployment details.

## License

Private — HiMarine Company
