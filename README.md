# Material Management – Data Preparation (Excel VBA)

An Excel VBA tool that takes 3–8 input files in **different layouts** and turns them into **one clean master data file**, with a data-quality report.

**Sample run:** 4 files (2 ERP exports, a supplier report with title rows and comma decimals, a CSV stock count). The tool read 177 rows in about 1 second and wrote 161 rows to the master file. It reported 6 incomplete records, 3 duplicates (one of them across two files) and 7 rows outside the date range. Each problem is listed with its source file and row number.

## What it does

- **File selection:** pick the files, or load the sample folder. Each file's layout ("profile") is detected from its column headers.
- **Profiles instead of code:** each source layout is one column on the `Profiles` sheet. That column holds the sheet name, CSV delimiter, date order, decimal separator, rows to skip, and the source header name for each standard field. To add a new client layout you add a column; the code does not change.
- **Robust reading:**
  - the header row is found automatically, even below title rows
  - dates stored as text are parsed (`28.11.2026`, `15/11/2026`, `2026-11-28`)
  - numbers with comma or point decimals are both read
  - `TOTAL` rows are skipped
  - units are standardised (`kom`/`PCS`/`pc` → `pcs`)
  - leading zeros in material codes are kept
- **Filters:** date range, locations, material code prefixes and zero quantities. There is also an option to include incomplete records.
- **Data quality:**
  - Checks: required fields, numbers, dates, negative quantities and unknown units.
  - Duplicates are found inside a file and across files, using configurable key fields.
- **Output:** `output/Master_Data_<timestamp>.xlsx` with four sheets:
  - **Master**: the standard layout, with status, notes, source file and row
  - **Quality**: per-file counts, completeness % and error analysis
  - **Errors**: one line per problem
  - **Stats**: long format, ready for Power BI

## Run it

1. Open `MaterialPrep_Tool.xlsx`, press **Alt+F11** → *File → Import File* → `MaterialPrep.bas`.
2. Save as **Excel Macro-Enabled Workbook (.xlsm)** in the same folder.
3. **Alt+F8** → `Setup` → *Run* (creates the buttons).
4. **Load sample files** → **Run data preparation**.

The code uses no external references, so it runs on any Excel 2010+ (Windows). Logic and expected results were cross-checked against an independent Python implementation.

All sample data (materials, documents, locations, suppliers) is fictional.
