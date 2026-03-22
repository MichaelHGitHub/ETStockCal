"""
Verify first worksheet has required headers (same rules as ExcelImportService: row 1, trim, case-insensitive).
Usage:
  python scripts/verify_workbook.py path/to/file.xlsx
"""
import sys
from pathlib import Path

REQUIRED = [
    "Date Acquired",
    "Date Sold",
    "Quantity",
    "Total Proceeds(USD)",
    "Adjusted Cost Basis (USD)",
    "Adjusted Gain/loss(USD)",
]

def norm(s: str) -> str:
    return s.strip()

def main():
    if len(sys.argv) < 2:
        print("Usage: python verify_workbook.py <file.xlsx>", file=sys.stderr)
        sys.exit(2)
    path = Path(sys.argv[1]).resolve()
    if not path.is_file():
        print(f"Not found: {path}", file=sys.stderr)
        sys.exit(1)

    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    row1 = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    headers = {}
    for i, v in enumerate(row1, start=1):
        if v is None:
            continue
        h = norm(str(v))
        if not h:
            continue
        key = h.casefold()
        if key not in headers:
            headers[key] = (h, i)

    missing = []
    for req in REQUIRED:
        if norm(req).casefold() not in headers:
            missing.append(req)

    print(f"File: {path}")
    print(f"First sheet: {wb.sheetnames[0]}")
    print("Headers found:", ", ".join(headers[k][0] for k in sorted(headers)))
    if missing:
        print("MISSING:", ", ".join(missing))
        sys.exit(1)
    print("OK: all required headers present.")
    # Count data rows (non-empty in any mapped column)
    wb.close()
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    col_indexes = [headers[norm(r).casefold()][1] for r in REQUIRED]
    data_rows = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None:
            continue
        vals = [row[c - 1] if c <= len(row) else None for c in col_indexes]
        if any(v not in (None, "") for v in vals):
            data_rows += 1
    print(f"Data rows (any required column non-empty): {data_rows}")
    sys.exit(0)

if __name__ == "__main__":
    main()
