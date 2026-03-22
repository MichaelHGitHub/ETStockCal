# Stock CAD Excel App — plan snapshot

This file is a snapshot of the project plan (requirements and design). It is stored in the repo for reference.

```yaml
name: Stock CAD Excel App
overview: "Build a new C# Windows desktop app that reads the first worksheet of a user-selected Excel file, fetches USD/CAD daily rates from the Bank of Canada Valet API (`FXUSDCAD`), and writes a **single** output workbook `trades_with_CAD.xlsx` beside the input: **sheet1** lists each trade with two extra columns for the resolved **USD/CAD rate on Date Acquired** and **USD/CAD rate on Date Sold**, plus the original and computed CAD columns."
todos:
  - id: setup-sln
    content: Create .NET 8 WPF (or WinForms) project under StockGainCal, add ClosedXML package
    status: completed
  - id: excel-import
    content: Implement first-sheet read, header matching, date/decimal parsing for required columns
    status: completed
  - id: boc-client
    content: Implement FXUSDCAD JSON fetch (date-range batches) and next-available-day resolver
    status: completed
  - id: export-xlsx
    content: Write trades_with_CAD.xlsx sheet1 with rate columns (acquired + sold) and CAD columns
    status: completed
  - id: ui-wireup
    content: File picker, run button, validation/errors, success message with output path
    status: completed
isProject: false
```

---

# Stock gain Excel converter (Windows 11, C#)

## Decisions locked in from your answers

| Topic            | Choice                                                                                                                                                                                                             |
| ---------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Platform         | C# desktop on Windows 11                                                                                                                                                                                           |
| Input            | User picks `.xlsx` / `.xlsm`; **read first worksheet only**                                                                                                                                                        |
| CAD math         | Total Proceeds(CAD) = Total Proceeds(USD) × rate(**Date Sold**); Adjusted Cost Basis(CAD) = Adjusted Cost Basis(USD) × rate(**Date Acquired**); Adjusted Gain/loss(CAD) = Proceeds(CAD) − Adjusted Cost Basis(CAD) |
| Missing BoC date | Use **next** calendar day that has a published rate (iterate forward until an observation exists)                                                                                                                  |
| Rate source      | [Bank of Canada Valet API](https://www.bankofcanada.ca/valet/docs), series **`FXUSDCAD`** — `v` is **CAD per 1 USD** (see `https://www.bankofcanada.ca/valet/observations/FXUSDCAD/json?recent=5`)                |
| Outputs          | **Single fixed file** `trades_with_CAD.xlsx` in the **same folder as the input file** (overwrites prior run if present)                                                                                            |

**Output filename**: `trades_with_CAD.xlsx` only (no separate rates file).

## Architecture

```mermaid
flowchart LR
  subgraph ui [UI]
    Pick[Pick Excel]
    Run[Generate]
  end
  subgraph proc [Processing]
    Read[Read first sheet headers and rows]
    Dates[Collect unique Acquired and Sold dates]
    Api[BoC Valet API FXUSDCAD]
    Map[Build date to resolved rate]
    Out[Write trades_with_CAD.xlsx sheet1 with rates and CAD]
  end
  Pick --> Read
  Run --> Dates --> Api --> Map
  Read --> Out
  Map --> Out
```

## Implementation outline

### 1. Project setup

- Create a **.NET 8** (LTS) **WPF** or **WinForms** app (WPF is a good default for Win 11 layout; WinForms is slightly simpler). Single project, `Nullable` enabled.
- References: **ClosedXML** for reading/writing Excel without installing Excel; **System.Text.Json** for API JSON (built-in).

### 2. Column detection (first worksheet)

- Locate columns by **header row** (assume row 1) using **case-insensitive** match after trim, for:
  - `Date Acquired`, `Date Sold`, `Quantity`, `Total Proceeds(USD)`, `Adjusted Cost Basis (USD)`, `Adjusted Gain/loss(USD)`
- If any required header is missing, show a clear error listing what was found vs expected.
- Parse `Date Acquired` / `Date Sold` as `DateOnly` or `DateTime` (date-only semantics); reject or skip rows with invalid dates (document behavior: **skip row with warning** vs **fail fast** — recommend **fail fast** on first bad date for data safety).

### 3. Bank of Canada rate fetch and “next business day” resolution

- **Collect** all unique dates from both columns (union), min/max for batching.
- Query observations in chunks via GET, e.g.  
  `https://www.bankofcanada.ca/valet/observations/FXUSDCAD/json?start_date={min}&end_date={max}`  
  (extend range if needed so weekend/holiday resolution can look **forward** within the window).
- Build a **sorted list** of `(observationDate, rate)` from the API response.
- For each **required** date `D`:
  - If an observation exists on `D`, use it.
  - Otherwise, find the **smallest observation date `T` where `T > D`** (next published day). If none exists within fetched data, **extend the API query** forward (e.g. add 30 days at a time) until a rate is found or a sensible cap is hit — then show an error.
- **Caching**: optional in-memory cache for the session; BoC recommends not hammering the API (rates update once daily).

### 4. Single output workbook — `trades_with_CAD.xlsx`

- Path: `{inputDirectory}\trades_with_CAD.xlsx` (fixed name; overwrites if it already exists).

**Sheet 1 only** (first/only worksheet — e.g. default `Sheet1` or `Trades`; no separate rate table sheet):

- **Must include `Date Acquired` and `Date Sold`**, copied from each input row (same calendar values as the source sheet). Do not omit dates from the output.
- **Exchange rate columns** use the **resolved Bank of Canada USD/CAD** value (CAD per 1 USD) for that row:
  - **`Exchange Rate (Date Acquired)`** — same rate used for **Adjusted Cost Basis(CAD)** (next-available-day rule applied to **Date Acquired**).
  - **`Exchange Rate (Date Sold)`** — same rate used for **Total Proceeds(CAD)** (next-available-day rule applied to **Date Sold**).
- **Sheet1 column order** (left to right; **no** empty column between `Date Sold` and `Exchange Rate (Date Sold)`):  
  `Date Acquired`, `Exchange Rate (Date Acquired)`, `Date Sold`, `Exchange Rate (Date Sold)`, `Quantity`, `Total Proceeds(USD)`, `Adjusted Cost Basis (USD)`, `Adjusted Gain/loss(USD)`, `Total Proceeds(CAD)`, `Adjusted Cost Basis(CAD)`, `Adjusted Gain/loss(CAD)`
- Formulas per row (unchanged):
  - `Total Proceeds(CAD)` = `Total Proceeds(USD)` × **Exchange Rate (Date Sold)**
  - `Adjusted Cost Basis(CAD)` = `Adjusted Cost Basis(USD)` × **Exchange Rate (Date Acquired)**
  - `Adjusted Gain/loss(CAD)` = `Total Proceeds(CAD)` − `Adjusted Cost Basis(CAD)`
- Preserve **Quantity** and original USD columns as read from the sheet (no recalculation of USD gain/loss unless you later ask to recompute from proceeds/cost).

### 5. UI behavior

- **Open file** dialog (filter: Excel).
- Display selected path; **Generate** runs validation + API + writes **one** output file.
- Show success message with the **output file path**, or consolidated error text (network failure, missing columns, unresolved dates).
- Consider a **busy indicator** while calling the API.

### 6. Edge cases to handle explicitly

- **Overwrite**: `trades_with_CAD.xlsx` will **overwrite** an existing file of that name in the same folder — mirror this in the success dialog (“file was overwritten”) or optional confirm prompt (your call).
- **Empty sheet / no data rows**: error with a friendly message.

## Files to create (greenfield)

- New solution under `c:\Code\StockGainCal`: e.g. `StockGainCal.sln`, `StockGainCal.csproj`, `App.xaml` / `MainWindow.xaml` (if WPF), plus small classes: `ExcelImportService`, `BankOfCanadaFxClient`, `RateResolver`, `ExcelExportService`.

## What we are not doing in v1 (unless you ask)

- Password-protected workbooks, macros execution, multiple input sheets, or non-Excel formats.
- Editing the **input** file in place (always write `trades_with_CAD.xlsx` beside it).
