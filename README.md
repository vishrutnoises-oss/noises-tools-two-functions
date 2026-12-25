# Noises Tools — Excel Mapper + Return Order Remover

Browser-based React + Vite app with two tools:
1. Excel Mapping: match a selected key in File 1 against File 2 and append the selected/available lookup data.
2. Remove Return Orders: read REFNO values from File 1 and remove every Shopify export row whose selected order-name/ID column matches one of those references.

## Supported files
- `.xlsx`
- `.xls`
- `.csv`

The first worksheet is read for Excel workbooks. CSV files are parsed by SheetJS. All processing happens in the browser; no backend or environment variables are required.

## Run locally
```bash
npm install
npm run dev
```
Open the local URL Vite prints.

## Build
```bash
npm run build
```
Vite creates `dist/`.

## Deploy to Vercel
- Push this folder to a GitHub repository.
- Import the repository into Vercel.
- Framework preset: Vite
- Build command: `npm run build`
- Output directory: `dist`
- Deploy.

## Return removal behavior
- Select the returns file column (e.g. `REFNO`).
- Select the Shopify export order identifier column (usually `Name`, e.g. `#1234`).
- Matching normalizes a leading `#`, whitespace, hyphens, and letter case.
- Every matching Shopify CSV row is removed. If an order has multiple line-item rows, all rows for that order are removed.
- Rows with blank order IDs are kept rather than silently discarded.
- The Excel report contains Cleaned Orders, Removed Returns, Matched Return IDs, Not Found REFNOs, and Summary.
