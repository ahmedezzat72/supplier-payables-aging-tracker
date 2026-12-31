# Supplier Payables React Pilot

Separate React experiment by Ahmed Ezzat Ahmed, built 2026-12-31 for comparison only.
The current live app stays untouched and keeps being developed:
https://ahmedezzat72.github.io/supplier-payables-aging-tracker/

Pilot link: https://ahmedezzat72.github.io/supplier-payables-aging-tracker/react-pilot/

## What is inside
- Supplier invoices, balances, aging buckets, as-of date, search, bucket filter, sortable table.
- Empty start, optional illustrative data, wipe by typing the Arabic word for delete.
- Local saving in IndexedDB, JSON backup and restore, print view, Arabic guide.
- Import CSV and XLSX with preview and numbered row errors; export XLSX and CSV.
- Money stored as integer piasters; aging total check must equal zero difference.

## Libraries actually installed
React 19, Vite, Motion, NumberFlow React, TanStack Table v8, Chart.js with
react-chartjs-2 (lazy loaded), PapaParse (lazy), read-excel-file and
write-excel-file (lazy), Dexie, Zod. All MIT except Dexie (Apache-2.0).
Magic UI and Animate UI are copy-in component collections for Tailwind and
shadcn, not npm libraries; their gradient and staggered-panel ideas were
implemented originally with Motion and CSS instead of adding Tailwind.

## Run
npm install, then npm run dev. Tests: npm test. Build: npm run build.
