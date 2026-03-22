namespace StockGainCal.Services;

/// <summary>
/// Bank of Canada daily FXUSDCAD resolution per plan:
/// if an observation exists on date D, use it; otherwise use the smallest observation date T where T &gt; D
/// (implemented as the first observation in ascending order with date &gt;= D, which matches both cases).
/// </summary>
public static class FxRateResolver
{
    public static decimal Resolve(IReadOnlyList<FxObservation> sortedAscending, DateOnly d)
    {
        if (sortedAscending.Count == 0)
            throw new InvalidOperationException("No FX observations loaded.");

        var i = LowerBound(sortedAscending, d);
        if (i >= sortedAscending.Count)
            throw new InvalidOperationException($"No USD/CAD observation on or after {d:yyyy-MM-dd} in the loaded data.");

        // Covers: exact D, or first published date strictly after D when D has no row.
        return sortedAscending[i].CadPerUsd;
    }

    /// <summary>First index i where sortedAscending[i].Date &gt;= d.</summary>
    private static int LowerBound(IReadOnlyList<FxObservation> a, DateOnly d)
    {
        var lo = 0;
        var hi = a.Count;
        while (lo < hi)
        {
            var mid = (lo + hi) >> 1;
            if (a[mid].Date < d)
                lo = mid + 1;
            else
                hi = mid;
        }
        return lo;
    }
}
