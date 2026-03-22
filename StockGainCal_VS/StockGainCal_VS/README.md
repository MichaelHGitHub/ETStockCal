# StockGainCal

Windows desktop app (**WPF**, **.NET 8**) that reads an Excel gain/loss export (USD), pulls **USD/CAD** from the [Bank of Canada Valet API](https://www.bankofcanada.ca/valet/docs) (`FXUSDCAD`), and writes **`trades_with_CAD.xlsx`** next to the input file.

## Documentation

| Document | Description |
|----------|-------------|
| [docs/PLAN.md](docs/PLAN.md) | Product plan and architecture (snapshot) |
| [docs/IMPLEMENTATION-NOTES.md](docs/IMPLEMENTATION-NOTES.md) | Column aliases, skipped rows, smoke test, etc. |
| [docs/SCRIPTS.md](docs/SCRIPTS.md) | Optional Python scripts |

## Requirements

- Windows (targets `net8.0-windows`)
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0)

## Run the app

```powershell
cd c:\Code\StockGainCal
dotnet run --project .\StockGainCal\StockGainCal.csproj -c Release
```

Use **Browse** to select `.xlsx` / `.xlsm`, then **Generate CAD file**. Output: `trades_with_CAD.xlsx` in the same folder as the input (overwrites if present).

## Build only

```powershell
dotnet build .\StockGainCal\StockGainCal.sln -c Release
```

## Solution layout

- `StockGainCal/` — WPF UI and services (`ExcelImportService`, `BankOfCanadaFxClient`, `FxRateLoader`, `FxRateResolver`, `ExcelExportService`)
- `SmokeImport/` — console smoke test for import (no FX API)
- `scripts/` — optional Python helpers (see [docs/SCRIPTS.md](docs/SCRIPTS.md))
- `TestData/` — sample workbook (if generated)

## Licence

Internal / personal use unless you add a licence file.
