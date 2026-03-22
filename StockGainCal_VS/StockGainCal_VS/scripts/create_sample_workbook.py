"""Create TestData/sample_trades.xlsx with headers matching StockGainCal import."""
from pathlib import Path

from openpyxl import Workbook

REQUIRED = [
    "Date Acquired",
    "Date Sold",
    "Quantity",
    "Total Proceeds(USD)",
    "Adjusted Cost Basis (USD)",
    "Adjusted Gain/loss(USD)",
]

def main():
    root = Path(__file__).resolve().parents[1]
    out = root / "TestData" / "sample_trades.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for col, h in enumerate(REQUIRED, start=1):
        ws.cell(1, col, h)
    # One sample row (dates chosen so BoC has FX data)
    ws.append([
        "2024-01-15",
        "2024-06-10",
        10,
        1000.00,
        800.00,
        200.00,
    ])
    wb.save(out)
    print(f"Wrote {out}")

if __name__ == "__main__":
    main()
