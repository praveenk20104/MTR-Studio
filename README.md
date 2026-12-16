# MTR Studio — Amazon MTR to GST-ready Excel

Created & Designed by **Praveen Kumar** · praveenk20104@gmail.com · https://praveenjha.netlify.app/

A static website that turns an Amazon **B2C / B2B MTR** report (.xlsx, .xlsm or .csv) into a formatted GST workbook.

**B2C (4 sheets):** Raw Data · B2C Sales (state × rate) · HSN Summary · Doc Summary
**B2B (5 sheets):** Raw Data · B2B Sales (GSTR-1 Table 4A) · B2B Credit Notes (Table 9B) · HSN Summary · Doc Summary

- Dates are shown as dd-mm-yyyy (date only), GST rates ×100.
- Quantity is the net quantity: Shipment +, Refund −, Cancel 0.
- B2C Sales, HSN Summary and Doc Summary are real Excel PivotTables built on the Raw Data sheet, each with a Seller GSTIN filter (cell B1). They refresh automatically when the file is opened.
- Doc Summary: Invoice Number × Transaction Type plus the Minimum / Maximum / Total / Cancelled / Final invoice box, which follows the GSTIN filter.

Everything runs in the visitor's browser (Web Worker), so files are never uploaded.

## Structure
```
index.html
assets/css/styles.css
assets/js/engine.js   – streaming XLSX/CSV reader, pivots, styled XLSX writer
assets/js/host.js     – processing host (worker or page fallback)
assets/js/worker.js   – background worker entry
assets/js/app.js      – user interface
assets/vendor/fflate.min.js  (MIT)
Fonts: Inter & Plus Jakarta Sans (SIL OFL 1.1), embedded in styles.css
vercel.json
```
No build step. Open through any static web server (workers do not run from `file://`).
