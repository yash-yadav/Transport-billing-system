# OM SAI RAM TRANSPORT — Automated Vehicle Billing System

## The Problem
Before this system, monthly carting and transport billing had to be handled manually inside Excel. Teams had to juggle multiple route weight sheets, look up rates from `Route_Config` by hand, reconcile separate diesel and advance entries across rows, catch inconsistent vehicle numbers or date formats on their own, and format individual A4 bills one by one. A single typo, missing column, or wrong date format could easily slip through until review time.

## The Solution
This project replaces that manual spreadsheet grind with an automated workflow powered by **Python, Streamlit, pandas, and openpyxl** (built with AI-assisted engineering). What used to take **5–6 days of manual Excel work** now finishes in **seconds**—validating every input upfront, generating a formatted multi-sheet Excel workbook, and giving operators a searchable A4 print/xerox preview in one place.

---

## Key Changes & Architecture

1. **Data Loading, Column Hygiene & Validation (`DataLoaderAndCleaner.py`)**
   - Added `_format_col_name` and `keep_and_clean_columns` so messy headers are normalized, expected columns are kept in a consistent order, and extra/unused columns are dropped automatically before row cleaning.
   - Replaced the single `Daily_Log` ingestion path with `_clean_and_merge_diesel_advance`, which reads and cleans **Diesel** and **Advance** files separately, normalizes vehicle numbers and route names, groups records by `(Date, Vehicle_No, Route)`, and runs a **Full Outer Join** so entries appearing in only one file (or on a day without a weight trip) are preserved with `0.0` defaults and combined remarks.
   - Enforced strict calculation and input rules: weights rounded to 3 decimals (`round(3)`), rates and amounts rounded to 2 decimals (`round(2)`), non-negative enforcement (`allow_negative=False`), strict user-selected date-format parsing, empty-row notices, route-config mismatch checks, and exact Excel row numbers in error messages via `exceptions.py`.

2. **Aggregation & Bill Packaging (`BillingAggregator.py`)**
   - Groups cleaned weights by vehicle, route, and date (supporting `W-1` and `W-2` split trips on the same day), merges grouped diesel and advance logs, attaches route-level `Per_Ton_Rate` and `Diesel_Rate`, and builds both per-vehicle/route datasets and a consolidated summary table.

3. **Workbook Generation (`ExcelBillWorkbookBuilder.py`)**
   - Builds a single downloadable multi-sheet Excel workbook (`SUMMARY` sheet plus individual A4-ready vehicle/route sheets) using `openpyxl` styles, borders, fills, and totals.

4. **Streamlit Interface & Cloud Readiness (`app.py`)**
   - Updated the upload flow from a single `Daily_Log` to **4 inputs**: **Route Weight Files (multiple `.xlsx`)**, **`Route_Config.xlsx`**, **Diesel File**, and **Advance File**, paired with a date-format dropdown (plus custom format input) and clear validation alerts.
   - Added `st.session_state` caching for generated workbooks and notices, a searchable vehicle-route selector, and a 1-click A4 HTML print/xerox preview showing freight, diesel cost, advance, and net payable.
   - Reorganized for root-level **Streamlit Community Cloud** deployment without virtual environment folders (`venv`) or cache directories.

---

## Project Structure

- `app.py` — Streamlit UI, 4-file uploaders, session state, download button, and A4 print preview
- `DataLoaderAndCleaner.py` — File loading, header cleanup, Diesel/Advance merge, and strict validation
- `BillingAggregator.py` — Weight splitting (`W-1`/`W-2`), log merging, rate attachment, and summary creation
- `ExcelBillWorkbookBuilder.py` — Multi-sheet `openpyxl` workbook builder
- `exceptions.py` — Custom billing, file, and route-mismatch exceptions
- `requirements.txt` — Runtime dependencies (`streamlit`, `pandas`, `openpyxl`)
- `.gitignore` — Excludes `venv`, `__pycache__`, temporary files, and local artifacts

---

## Expected Inputs & Rules

- **Route Weight Files (`.xlsx`)**: Named after each route in `Route_Config` (for example, `BARDOLI.xlsx`); requires `Date`, `Vehicle_No`, `Weight` (extra columns are ignored).
- **`Route_Config.xlsx`**: Must contain sheet `Route_Config` with positive `Per_Ton_Rate` and `Diesel_Rate` values per `Route`.
- **Diesel File (`.xlsx`)**: First sheet; requires `Date`, `Vehicle_No`, `Diesel_Litre` (optional `Route`).
- **Advance File (`.xlsx`)**: First sheet; requires `Date`, `Vehicle_No`, `Advance`, `Remark` (optional `Route`).
- **Date Format**: Must match the selected format (such as `DD/MM/YYYY`, `MM/DD/YYYY`, `YYYY-MM-DD`, or a custom format).

---

## How to Run Locally

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
