# Automated Oracle vs Rubik Feed Validation and Reconciliation

Python + pandas + Windows Batch + Task Scheduler for daily feed-count reconciliation across 12 operating companies.

## Table of Contents
- [Overview](#overview)
- [Workflow](#workflow)
- [Validation logic](#validation-logic)
- [Repository structure](#repository-structure)
- [Setup](#setup)
- [Windows Task Scheduler](#windows-task-scheduler)
- [Known limitations](#known-limitations)
- [Security](#security)

## Overview
This project consolidates Oracle and Rubik daily feed-count extracts into separate OpCo worksheets, compares counts by OpCo and normalized table name, categorizes discrepancies, and produces a final Excel workbook. The Windows batch file runs the four Python stages sequentially and can be scheduled daily using Windows Task Scheduler.

**Problem:** Manual daily consolidation and comparison across operating companies is repetitive and risks inconsistent reporting. **Objective:** Standardize reconciliation and generate repeatable exception reports.

**Technologies:** Python, pandas, openpyxl, xlrd, Excel, Windows batch scripting, PowerShell (optional), Windows Task Scheduler, Git.

## Workflow
1. `src/Oracle_Daily_feed.py`: reads Oracle CSV/TSV/TXT/XLS/XLSX extracts and writes `Oracle_Daily_Feed_validation_YYYYMMDD.xlsx` with OpCo sheets.
2. `src/Rubik_Daily_Feed.py`: reads Rubik CSV extracts and writes `Rubik_Daily_Feed_Validation_YYYYMMDD.xlsx`.
3. `src/Final_Feed_Validation.py`: compares shared sheets on `OPCO` and normalized `TABLE_NAME`, calculates `ORACLE_COUNT - RUBIK_COUNT`, and writes `Final_Comparison_YYYYMMDD.xlsx`.
4. `src/Final_Validation_datalake.py`: consolidates comparison sheets and writes `Feed_validation_Datalake_YYYYMMDD.xlsx` with `No_mismatch`, `Greater_than_5k`, `Less_Variance`, and `Mismatch` tabs. The `Mismatch` tab is a small completeness improvement over the supplied script.
5. `batch/feed_validation.bat`: executes all four scripts in order, stops on a nonzero process exit code, and is suitable for unattended scheduling after environment setup.

**OpCos:** MW, UG, TZ, GA, ZM, TD, CG, MG, SY, DRC, NE, KE.

## Validation logic
`DIFFERENCE = ORACLE_COUNT - RUBIK_COUNT`

| TAGGING | Condition |
| --- | --- |
| No mismatch | Difference = 0 |
| Less mismatch | 0 < abs(Difference) <= 5000 |
| >5000 mismatch | abs(Difference) > 5000 |
| Mismatch | Difference missing or not numeric |

## Repository structure
```text
automated-feed-validation-reconciliation/
├── README.md
├── requirements.txt
├── .gitignore
├── src/
│   ├── Oracle_Daily_feed.py
│   ├── Rubik_Daily_Feed.py
│   ├── Final_Feed_Validation.py
│   └── Final_Validation_datalake.py
├── batch/feed_validation.bat
├── notebooks/
├── data/raw/oracle/
├── data/raw/rubik/
├── data/processed/
├── data/daily_variance/
├── reports/
└── docs/methodology.md
```

## Setup
Requires Python 3.10+ and Windows for the batch/scheduler integration.

```powershell
pip install -r requirements.txt
```

Put authorized Oracle source files under `data/raw/oracle/` and Rubik CSVs under `data/raw/rubik/`. The scripts default to `data/daily_variance/` for intermediate workbooks and `reports/` for final output.

Override paths with environment variables if necessary: `FEED_ORACLE_DIR`, `FEED_RUBIK_DIR`, `FEED_DAILY_DIR`, `FEED_FINAL_DIR`. Set `PYTHON_EXE` to your preferred Python executable when running the batch file.

Run manually from the repository root:
```powershell
.\batch\feed_validation.bat
```

Input filenames must begin with a recognized OpCo code, and count files must contain the fields expected by the scripts (`OPCO`, `TABLE_NAME`, `COUNT_ORACLE` or `ORACLE_COUNT`, and `COUNT_RUBIK` or `RUBIK_COUNT`). The reports use **yesterday's date** in `YYYYMMDD` format.

## Windows Task Scheduler
Create a daily task with action **Start a program**:
- Program: `C:\Windows\System32\cmd.exe`
- Arguments: `/c ""C:\path\to\automated-feed-validation-reconciliation\batch\feed_validation.bat""`
- Run using an account authorized to access the input folders.
- Schedule after source feeds arrive; disable overlapping runs and monitor task history.

## Known limitations
- This package is a sanitized adaptation of the supplied scripts; **syntax checked but not end-to-end tested with actual feeds**.
- The comparison is **Oracle-left-joined to Rubik**: Rubik-only records are not detected.
- Only worksheets present in both workbooks are compared; absent OpCo sheets are skipped.
- The original consolidation picks the first recognized file for an OpCo and does not validate data freshness.
- Duplicate table keys can multiply rows. Add uniqueness checks before production use.
- In the original Oracle script, error logs can be written to an `Info` sheet; inspect them when present.
- The batch detects nonzero process exit codes, but scripts that suppress errors internally can still yield incomplete results.

## Security
Never commit corporate network paths, credentials, real feed extracts, or proprietary configuration values without authorization. Use sanitized or synthetic examples for a public portfolio.

## Author
**Somya Singhal** | Python, SQL, ETL, Data Quality & Reconciliation
