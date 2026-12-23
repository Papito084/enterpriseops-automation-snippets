# EnterpriseOps Automation Snippets

Production-ready, dependency-minimal snippets for **Excel VBA**, **Google Apps Script**, and **Python** built for finance, FP&A, accounting, and operations teams.

Part of the **EnterpriseOps** technical publication network:

- **[ExcelOps](https://excel.enterpriseops.dev)** — Excel VBA automation, memory-array processing, and Power Query M-code ETL.
- **[SheetsOps](https://sheets.enterpriseops.dev)** — Google Sheets formula architecture, QUERY optimization, and Google Apps Script workflows.
- **[PythonOps](https://python.enterpriseops.dev)** — Enterprise Python automation, FinOps reconciliations, and data engineering pipelines.

## Contents

### 1. Excel VBA — `excel-vba/FastArrayLookup.bas`
Replaces slow cell-by-cell `VLOOKUP` / `WorksheetFunction` loops with an in-memory `Scripting.Dictionary` lookup over `Variant` arrays, with `Option Explicit`, explicit cleanup, and `Application` state restoration.

Recommended guides on ExcelOps:
- [Accelerate VBA Loops on Large Datasets](https://excel.enterpriseops.dev/posts/accelerate-vba-loop-large-dataset-enterprise-excel/)
- [Automate Financial Reconciliation with Excel VBA & Power Query](https://excel.enterpriseops.dev/posts/automate-financial-reconciliation-vba-power-query-enterprise-model/)
- [Advanced Power Query Custom Functions for Financial Data](https://excel.enterpriseops.dev/posts/advanced-power-query-custom-functions-financial-data-transformation/)

### 2. Google Apps Script — `google-apps-script/BatchSheetWriter.gs`
Production helper that uses `LockService`, batch `getValues()` / `setValues()`, and exponential backoff to update Google Sheets safely without hitting per-call latency limits or concurrent write corruption.

Recommended guides on SheetsOps:
- [Batch Update (`getValues` / `setValues`) Performance Optimization](https://sheets.enterpriseops.dev/posts/google-apps-script-batch-update-getvalues-setvalues-performance-optimization/)
- [Bulk Delete Rows Performance Best Practices](https://sheets.enterpriseops.dev/posts/google-apps-script-bulk-delete-rows-performance-best-practices/)
- [Connect Google Sheets to PostgreSQL External Database](https://sheets.enterpriseops.dev/posts/google-apps-script-connect-google-sheets-to-postgresql-external-database/)

### 3. Python — `python/chunked_csv_pipeline.py`
Typed Python 3.11+ streaming CSV aggregator using Pandas `chunksize` and explicit `dtype` maps to process multi-gigabyte financial exports with bounded RAM usage.

Recommended guides on PythonOps:
- [Export Pandas DataFrames to Formatted Multi-Sheet Excel Workbooks](https://python.enterpriseops.dev/posts/pandas-export-dataframe-to-excel-multiple-sheets-formatted-tables-openpyxl/)
- [AsyncPG Connection Pool & Deadlock Prevention Best Practices](https://python.enterpriseops.dev/posts/python-asyncpg-connection-pool-deadlock-prevention-best-practices/)
- [Automated Three-Way Invoice Matching in Python](https://python.enterpriseops.dev/posts/python-automated-three-way-invoice-matching-accounts-payable/)

## License

MIT — feel free to adapt these utilities inside your own workbooks, Workspace scripts, and internal pipelines.
