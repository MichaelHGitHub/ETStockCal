# Implementation notes (beyond the base plan)

These behaviors were added while integrating real broker exports (e.g. `G&L_Expanded.xlsx`) and running on Windows.

## Column header aliases

The plan names columns like `Total Proceeds(USD)`. Some exports use shorter names. `ExcelImportService` resolves the first matching header (trimmed, case-insensitive):

| Logical field (used internally) | Accepted aliases |
|--------------------------------|------------------|
| Date Acquired | `Date Acquired` |
| Date Sold | `Date Sold` |
| Quantity | `Quantity` |
| Total Proceeds(USD) | `Total Proceeds(USD)`, `Total Proceeds` |
| Adjusted Cost Basis (USD) | `Adjusted Cost Basis (USD)`, `Adjusted Cost Basis` |
| Adjusted Gain/loss(USD) | `Adjusted Gain/loss(USD)`, `Adjusted Gain/Loss`, `Adjusted Gain/loss` |

## Rows skipped (not errors)

- Rows where **both** all mapped required cells are empty (`IsRowEmpty`).
- Rows where **Date Acquired** or **Date Sold** is blank (e.g. **Summary** lines that still have quantity).

Invalid **non-empty** dates or numbers still fail with a row-level error.

## Reading while Excel has the file open

The import opens the workbook with `FileStream` and `FileShare.ReadWrite | FileShare.Delete` so reads can succeed when another process holds the file (when the OS allows it).

## FX resolution

`FxRateResolver` uses the first Bank of Canada observation on or after each required calendar date (sorted `FXUSDCAD` series). `FxRateLoader` widens the API date range until all required dates resolve or a cap is hit.

## Smoke test console

Project **`SmokeImport`** references the main app and runs `ExcelImportService` only (no API). Useful for validating headers and row counts:

```powershell
dotnet run --project SmokeImport\SmokeImport.csproj -c Release -- "C:\path\to\file.xlsx"
```

## .NET SDK

Target: **.NET 8** Windows (`net8.0-windows`). Install the [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) or `winget install Microsoft.DotNet.SDK.8`.
