using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Text.Json;

namespace StockGainCal.Services;

public sealed class BankOfCanadaFxClient
{
    private const string BaseUrl = "https://www.bankofcanada.ca/valet/observations/FXUSDCAD/json";
    private static readonly HttpClient Http = CreateHttp();

    private static HttpClient CreateHttp()
    {
        var http = new HttpClient { Timeout = TimeSpan.FromSeconds(60) };
        http.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", "StockGainCal/1.0");
        return http;
    }

    public async Task<IReadOnlyList<FxObservation>> FetchAsync(DateOnly start, DateOnly end, CancellationToken cancellationToken = default)
    {
        if (end < start)
            throw new ArgumentException("end must be >= start.", nameof(end));

        var url = $"{BaseUrl}?start_date={start:yyyy-MM-dd}&end_date={end:yyyy-MM-dd}";
        using var response = await Http.GetAsync(url, cancellationToken).ConfigureAwait(false);
        response.EnsureSuccessStatusCode();
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        return ParseObservations(stream);
    }

    internal static IReadOnlyList<FxObservation> ParseObservations(Stream utf8Json)
    {
        using var doc = JsonDocument.Parse(utf8Json);
        if (!doc.RootElement.TryGetProperty("observations", out var observations))
            return Array.Empty<FxObservation>();

        var list = new List<FxObservation>();
        foreach (var obs in observations.EnumerateArray())
        {
            if (!obs.TryGetProperty("d", out var dEl))
                continue;
            var dStr = dEl.GetString();
            if (string.IsNullOrEmpty(dStr) || !DateOnly.TryParse(dStr, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                continue;

            if (!obs.TryGetProperty("FXUSDCAD", out var series) || series.ValueKind == JsonValueKind.Null)
                continue;
            if (!series.TryGetProperty("v", out var vEl))
                continue;
            var vStr = vEl.GetString();
            if (string.IsNullOrEmpty(vStr))
                continue;
            if (!decimal.TryParse(vStr, NumberStyles.Number, CultureInfo.InvariantCulture, out var rate))
                continue;

            list.Add(new FxObservation(date, rate));
        }

        list.Sort((a, b) => a.Date.CompareTo(b.Date));
        return list;
    }
}
