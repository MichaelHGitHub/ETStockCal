using ClosedXML.Excel;
using StockGainCal.Models;

namespace StockGainCal.Services;

public sealed class ExcelExportService
{
    public static readonly string[] OutputHeaders =
    {
        "Date Acquired",
        "Exchange Rate (Date Acquired)",
        "Date Sold",
        "Exchange Rate (Date Sold)",
        "Quantity",
        "Total Proceeds(USD)",
        "Adjusted Cost Basis (USD)",
        "Adjusted Gain/loss(USD)",
        "Total Proceeds(CAD)",
        "Adjusted Cost Basis(CAD)",
        "Adjusted Gain/loss(CAD)",
    };

    public void Write(string outputPath, IReadOnlyList<TradeRow> rows, IReadOnlyList<FxObservation> fxSorted)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.Worksheets.Add("Sheet1");

        for (var c = 0; c < OutputHeaders.Length; c++)
            ws.Cell(1, c + 1).Value = OutputHeaders[c];

        var rowIndex = 2;
        foreach (var t in rows)
        {
            var rateAcq = FxRateResolver.Resolve(fxSorted, t.DateAcquired);
            var rateSold = FxRateResolver.Resolve(fxSorted, t.DateSold);

            var proceedsCad = t.TotalProceedsUsd * rateSold;
            var costCad = t.AdjustedCostBasisUsd * rateAcq;
            var gainCad = proceedsCad - costCad;

            ws.Cell(rowIndex, 1).Value = t.DateAcquired.ToDateTime(TimeOnly.MinValue);
            ws.Cell(rowIndex, 1).Style.DateFormat.Format = "yyyy-mm-dd";
            ws.Cell(rowIndex, 2).Value = rateAcq;

            ws.Cell(rowIndex, 3).Value = t.DateSold.ToDateTime(TimeOnly.MinValue);
            ws.Cell(rowIndex, 3).Style.DateFormat.Format = "yyyy-mm-dd";
            ws.Cell(rowIndex, 4).Value = rateSold;

            ws.Cell(rowIndex, 5).Value = t.Quantity;
            ws.Cell(rowIndex, 6).Value = t.TotalProceedsUsd;
            ws.Cell(rowIndex, 7).Value = t.AdjustedCostBasisUsd;
            ws.Cell(rowIndex, 8).Value = t.AdjustedGainLossUsd;
            ws.Cell(rowIndex, 9).Value = proceedsCad;
            ws.Cell(rowIndex, 10).Value = costCad;
            ws.Cell(rowIndex, 11).Value = gainCad;

            rowIndex++;
        }

        ws.SheetView.FreezeRows(1);
        for (var c = 1; c <= OutputHeaders.Length; c++)
            ws.Column(c).AdjustToContents();
        workbook.SaveAs(outputPath);
    }
}
