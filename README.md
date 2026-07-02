# CSV Diff Utility (Initial Version)

Local command-line utility to compare two CSV files using dynamic key columns.

## What it does

- Compare two CSV files
- Accept 1..N key columns (`--key` can be repeated)
- Output rows that are:
  - added (only in right file)
  - removed (only in left file)
  - changed (present in both but non-key values differ)
- Optional `unchanged` output
- Duplicate key reports for each file
- Duplicate handling strategy: error, first, last
- Optional Excel workbook output
- Interactive key selection mode
- Canonicalize common date formats before diffing so equivalent dates compare equal
- Surface duplicate counts in ETL summary and write Source_Duplicates and Target_Duplicates tabs
- Map source and target primary key columns even when their names differ
- Map all source/target columns and choose which mapped columns are part of the primary key

## Setup

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Run

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --outdir .\output
```

## Simple UI (Local)

One-click launch (Windows):

- Double-click Launch_CSV_Diff_UI.bat, or
- Double-click Launch_CSV_Diff_UI.vbs

This starts the local Streamlit UI without opening PowerShell in the project path manually.

Desktop shortcut (Windows):

- Double-click Create_Desktop_Shortcut.bat once.
- It creates a desktop shortcut named CSV Diff Utility.
- After that, double-click the desktop shortcut to launch the UI.

Run this command to start a local browser UI:

```powershell
python -m streamlit run .\streamlit_app.py
```

UI flow:

- Enter source and target CSV file paths, or use Browse source and Browse target buttons.
- Click Load columns.
- Use either shared key selection, or enable full column mapping and mark mapped rows as PK.
- Click Submit and run diff.
- Review summary and output files list in the UI.
- Use Reset All to clear form state and restore defaults.

Multiple keys example:

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key company --key region --key account_id --outdir .\output
```

Include unchanged rows:

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --outdir .\output --include-unchanged
```

Interactive key selection (if `--key` is not provided):

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --interactive-keys --outdir .\output
```

List left/right/shared columns first:

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --list-columns
```

Duplicate handling options:

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --duplicate-strategy error
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --duplicate-strategy first
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --duplicate-strategy last
```

Write Excel workbook output (`diff_report.xlsx`):

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --outdir .\output --excel
```

Write ETL-style workbook similar to sample (`ETL_Data_Comparison_Results_YYYYMMDDHHMMSS.xlsx`):

```powershell
python csv_diff_tool.py --left .\data\old.csv --right .\data\new.csv --key id --outdir .\output --etl-style-report
```

Map source and target keys with different names:

```powershell
python csv_diff_tool.py --left .\data\source.csv --right .\data\target.csv --key-map company=Comp --key region --outdir .\output
```

Map all columns and mark PK columns explicitly:

```powershell
python csv_diff_tool.py --left .\data\source.csv --right .\data\target.csv --column-map company=comp --column-map region=region --column-map account_id=acct_id --column-map status=status --column-map amount=amnt --pk-map company=comp --pk-map region=region --pk-map account_id=acct_id --outdir .\output
```

## Output files

- summary.json
- added.csv
- removed.csv
- changed.csv
- unchanged.csv (optional)
- duplicate_keys_left.csv (only if duplicates exist)
- duplicate_keys_right.csv (only if duplicates exist)
- diff_report.xlsx (optional)
