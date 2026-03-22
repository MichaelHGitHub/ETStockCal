# Python helper scripts

Optional tools under `scripts\`. Requires Python 3 and `openpyxl`:

```powershell
pip install openpyxl
```

## `create_sample_workbook.py`

Creates `TestData\sample_trades.xlsx` with the canonical column headers and one sample row (for quick manual testing).

```powershell
python scripts\create_sample_workbook.py
```

## `verify_workbook.py`

Checks that the **first worksheet** row 1 contains all required headers (same names as the original plan, not aliases). Use this to validate strict templates.

```powershell
python scripts\verify_workbook.py "C:\path\to\file.xlsx"
```

**Note:** Files that only use broker aliases (`Total Proceeds`, etc.) will report “MISSING” unless you extend the script to match `ExcelImportService` aliases.
