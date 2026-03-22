using System.IO;
using ClosedXML.Excel;
using StockGainCal.Models;

namespace StockGainCal.Services;

public sealed class ExcelImportService
{
    /// <summary>Canonical names (for errors) and acceptable first-row header aliases (trimmed, case-insensitive).</summary>
    private static readonly (string Canonical, string[] Aliases)[] ColumnSpecs =
    {
        ("Date Acquired", ["Date Acquired"]),
        ("Date Sold", ["Date Sold"]),
        ("Quantity", ["Quantity"]),
        ("Total Proceeds(USD)", ["Total Proceeds(USD)", "Total Proceeds"]),
        ("Adjusted Cost Basis (USD)", ["Adjusted Cost Basis (USD)", "Adjusted Cost Basis"]),
        ("Adjusted Gain/loss(USD)", ["Adjusted Gain/loss(USD)", "Adjusted Gain/Loss", "Adjusted Gain/loss"]),
    };

    public ImportResult Import(string filePath)
    {
        // Allow read while another app (e.g. Excel) has the file open.
        using var stream = new FileStream(
            filePath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        using var workbook = new XLWorkbook(stream);
        var ws = workbook.Worksheet(1);
        var firstRow = ws.FirstRowUsed();
        if (firstRow is null)
            return ImportResult.Fail("The first worksheet is empty.");

        var headerRow = firstRow.RowNumber();
        var headerMap = BuildHeaderMap(ws, headerRow);

        var resolved = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var missing = new List<string>();
        foreach (var (canonical, aliases) in ColumnSpecs)
        {
            if (TryResolveColumn(headerMap, aliases, out var col))
                resolved[canonical] = col;
            else
                missing.Add($"{canonical} (no column matching: {string.Join(" | ", aliases)})");
        }

        if (missing.Count > 0)
        {
            var found = string.Join(", ", headerMap.Keys.OrderBy(k => k));
            return ImportResult.Fail(
                $"Missing column(s):{Environment.NewLine}{string.Join(Environment.NewLine, missing)}{Environment.NewLine}Found headers: {found}");
        }

        var requiredCols = resolved.Values.ToHashSet();
        var rows = new List<TradeRow>();
        var lastRow = ws.LastRowUsed()?.RowNumber() ?? headerRow;
        for (var r = headerRow + 1; r <= lastRow; r++)
        {
            if (IsRowEmpty(ws, r, requiredCols))
                continue;

            // Skip summary / spacer rows (e.g. Record Type = Summary) that omit trade dates.
            if (IsMissingTradeDates(ws, r, resolved))
                continue;

            var dateAcquired = TryGetDate(ws, r, resolved["Date Acquired"], "Date Acquired", out var daErr);
            if (daErr is not null)
                return ImportResult.Fail($"Row {r}: {daErr}");

            var dateSold = TryGetDate(ws, r, resolved["Date Sold"], "Date Sold", out var dsErr);
            if (dsErr is not null)
                return ImportResult.Fail($"Row {r}: {dsErr}");

            var qty = TryGetDecimal(ws, r, resolved["Quantity"], "Quantity", out var qErr);
            if (qErr is not null)
                return ImportResult.Fail($"Row {r}: {qErr}");

            var proceeds = TryGetDecimal(ws, r, resolved["Total Proceeds(USD)"], "Total Proceeds(USD)", out var pErr);
            if (pErr is not null)
                return ImportResult.Fail($"Row {r}: {pErr}");

            var cost = TryGetDecimal(ws, r, resolved["Adjusted Cost Basis (USD)"], "Adjusted Cost Basis (USD)", out var cErr);
            if (cErr is not null)
                return ImportResult.Fail($"Row {r}: {cErr}");

            var gain = TryGetDecimal(ws, r, resolved["Adjusted Gain/loss(USD)"], "Adjusted Gain/loss(USD)", out var gErr);
            if (gErr is not null)
                return ImportResult.Fail($"Row {r}: {gErr}");

            rows.Add(new TradeRow
            {
                SourceExcelRow = r,
                DateAcquired = dateAcquired,
                DateSold = dateSold,
                Quantity = qty,
                TotalProceedsUsd = proceeds,
                AdjustedCostBasisUsd = cost,
                AdjustedGainLossUsd = gain,
            });
        }

        if (rows.Count == 0)
            return ImportResult.Fail("No data rows found under the header row.");

        return ImportResult.Ok(rows);
    }

    private static bool TryResolveColumn(
        IReadOnlyDictionary<string, int> headerMap,
        IReadOnlyList<string> aliases,
        out int columnNumber)
    {
        foreach (var a in aliases)
        {
            var key = NormalizeHeader(a);
            if (headerMap.TryGetValue(key, out columnNumber))
                return true;
        }

        columnNumber = 0;
        return false;
    }

    private static bool IsRowEmpty(IXLWorksheet ws, int row, IReadOnlyCollection<int> requiredColumns)
    {
        foreach (var col in requiredColumns)
        {
            if (!ws.Cell(row, col).IsEmpty(XLCellsUsedOptions.AllContents))
                return false;
        }
        return true;
    }

    private static bool IsMissingTradeDates(IXLWorksheet ws, int row, IReadOnlyDictionary<string, int> resolved)
    {
        return ws.Cell(row, resolved["Date Acquired"]).IsEmpty(XLCellsUsedOptions.AllContents)
               || ws.Cell(row, resolved["Date Sold"]).IsEmpty(XLCellsUsedOptions.AllContents);
    }

    private static Dictionary<string, int> BuildHeaderMap(IXLWorksheet ws, int headerRow)
    {
        var row = ws.Row(headerRow);
        var lastCol = row.LastCellUsed()?.Address.ColumnNumber ?? 1;
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var c = 1; c <= lastCol; c++)
        {
            var text = row.Cell(c).GetString().Trim();
            if (text.Length == 0)
                continue;
            var key = NormalizeHeader(text);
            if (!map.ContainsKey(key))
                map[key] = c;
        }
        return map;
    }

    private static string NormalizeHeader(string header) => header.Trim();

    private static DateOnly TryGetDate(IXLWorksheet ws, int row, int col, string displayName, out string? error)
    {
        error = null;
        var cell = ws.Cell(row, col);
        if (cell.IsEmpty())
        {
            error = $"{displayName} is empty.";
            return default;
        }

        if (cell.TryGetValue(out DateTime dt))
            return DateOnly.FromDateTime(dt.Date);

        if (DateTime.TryParse(cell.GetString(), out var parsed))
            return DateOnly.FromDateTime(parsed.Date);

        if (DateOnly.TryParse(cell.GetString(), out var d))
            return d;

        error = $"{displayName} is not a valid date.";
        return default;
    }

    private static decimal TryGetDecimal(IXLWorksheet ws, int row, int col, string displayName, out string? error)
    {
        error = null;
        var cell = ws.Cell(row, col);
        if (cell.IsEmpty())
        {
            error = $"{displayName} is empty.";
            return 0;
        }

        if (cell.TryGetValue(out double dbl))
            return (decimal)dbl;

        var s = cell.GetString().Trim();
        if (decimal.TryParse(s, System.Globalization.NumberStyles.Number, System.Globalization.CultureInfo.CurrentCulture, out var dec))
            return dec;
        if (decimal.TryParse(s, System.Globalization.NumberStyles.Number, System.Globalization.CultureInfo.InvariantCulture, out dec))
            return dec;

        error = $"{displayName} is not a valid number.";
        return 0;
    }
}

public sealed class ImportResult
{
    public bool Success { get; private init; }
    public string? ErrorMessage { get; private init; }
    public IReadOnlyList<TradeRow>? Rows { get; private init; }

    public static ImportResult Ok(IReadOnlyList<TradeRow> rows) => new()
    {
        Success = true,
        Rows = rows,
    };

    public static ImportResult Fail(string message) => new()
    {
        Success = false,
        ErrorMessage = message,
    };
}
