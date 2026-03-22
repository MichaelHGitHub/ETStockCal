namespace StockGainCal.Services;

public sealed class FxRateLoader
{
    private readonly BankOfCanadaFxClient _client = new();

    public async Task<IReadOnlyList<FxObservation>> LoadCoveringAsync(
        IReadOnlyCollection<DateOnly> requiredDates,
        CancellationToken cancellationToken = default)
    {
        if (requiredDates.Count == 0)
            return Array.Empty<FxObservation>();

        var min = requiredDates.Min();
        var max = requiredDates.Max();
        var merged = new SortedDictionary<DateOnly, decimal>();

        var end = max.AddDays(60);
        const int maxIterations = 48;

        for (var iter = 0; iter < maxIterations; iter++)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var batch = await _client.FetchAsync(min, end, cancellationToken).ConfigureAwait(false);
            foreach (var o in batch)
                merged[o.Date] = o.CadPerUsd;

            var list = merged.Select(kv => new FxObservation(kv.Key, kv.Value)).ToList();

            var allCovered = requiredDates.All(d => CanResolve(list, d));
            if (allCovered)
                return list;

            if (end > max.AddYears(5))
            {
                throw new InvalidOperationException(
                    "Could not load a Bank of Canada USD/CAD rate on or after every required date. Check your dates (including very future sale dates).");
            }

            end = end.AddDays(90);
        }

        throw new InvalidOperationException("Could not load sufficient FX observations after multiple attempts.");
    }

    private static bool CanResolve(IReadOnlyList<FxObservation> sorted, DateOnly d)
    {
        if (sorted.Count == 0)
            return false;

        var lo = 0;
        var hi = sorted.Count;
        while (lo < hi)
        {
            var mid = (lo + hi) >> 1;
            if (sorted[mid].Date < d)
                lo = mid + 1;
            else
                hi = mid;
        }

        return lo < sorted.Count;
    }
}
