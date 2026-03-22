namespace StockGainCal.Models;

public sealed class TradeRow
{
    public required int SourceExcelRow { get; init; }
    public required DateOnly DateAcquired { get; init; }
    public required DateOnly DateSold { get; init; }
    public required decimal Quantity { get; init; }
    public required decimal TotalProceedsUsd { get; init; }
    public required decimal AdjustedCostBasisUsd { get; init; }
    public required decimal AdjustedGainLossUsd { get; init; }
}
