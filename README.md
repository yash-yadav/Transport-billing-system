# Transport Billing System (OM SAI RAM TRANSPORT)

A Streamlit-based carting and transport billing application that cleans route weight sheets, configuration rates, and separate Diesel and Advance records to generate a multi-sheet Excel workbook (`SUMMARY` + per-vehicle/route bills) and an A4 xerox-ready print preview.

## Key Features

- **Modular 3-Class Architecture**
  - `DataLoaderAndCleaner`: Loads and validates `Route_Config`, route-named weight files, and separate Diesel and Advance files.
  - `BillingAggregator`: Groups weights (`W-1`, `W-2`, total weight), merges logs, attaches route rates, and builds per-vehicle/route datasets plus a summary sheet.
  - `ExcelBillWorkbookBuilder`: Builds the downloadable multi-sheet `.xlsx` workbook.
  - `BillingStreamlitApp` (`app.py`): Provides file uploaders, date format selection (including custom formats), error alerts, Excel download, vehicle search, and A4 HTML print preview.
- **Separate Diesel & Advance Workflow**
  - Replaced the single `Daily_Log` upload with dedicated Diesel and Advance file inputs.
  - Cleans, normalizes, and groups both logs independently before performing a full outer join on `(Date, Vehicle_No, Route)` so entries present in only one log are not lost.
- **Column Standardization**
  - Uses `_format_col_name` and `keep_and_clean_columns` to normalize header casing/spacing and drop extra unused columns automatically.
- **Strict Rounding & Validation Rules**
  - Weight values rounded to 3 decimals (`round(3)`), money/rates rounded to 2 decimals (`round(2)`), non-negative enforcement by default, and row-level error messages via `exceptions.py`.

## Project Structure

Keep these files in the repository root (do not upload `venv` or `__pycache__`):

```text
├── app.py
├── DataLoaderAndCleaner.py
├── BillingAggregator.py
├── ExcelBillWorkbookBuilder.py
├── exceptions.py
├── requirements.txt
└── README.md
