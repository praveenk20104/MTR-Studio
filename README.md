# MTR Studio — Amazon MTR to GST-ready Excel

Created & Designed by **Praveen Kumar** · praveenk20104@gmail.com · https://praveenjha.netlify.app/

A static website that turns an Amazon **B2C / B2B MTR** report (.xlsx, .xlsm or .csv) into a formatted 4-sheet Excel workbook:

1. **B2C Sales Raw Data** – the 15 mandatory columns, GST rates ×100, auto-fitted widths, filters, frozen header
2. **B2C Sales** – Ship To State × Cgst/Sgst/(Utgst)/Igst Rate → Sum of Quantity, Tax Exclusive Gross, Total Tax Amount
3. **HSN Summary** – same layout grouped by Hsn/sac
4. **Doc Summary** – Invoice Number × Transaction Type list + Min/Max/Total/Cancelled/Final invoice series box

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
assets/fonts/*.woff2  – Inter & Plus Jakarta Sans (SIL OFL 1.1)
vercel.json
```
No build step. Open through any static web server (workers do not run from `file://`).
