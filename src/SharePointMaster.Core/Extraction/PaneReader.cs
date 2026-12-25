using System.Text.Json;
using Microsoft.Playwright;

namespace SharePointMaster.Core.Extraction;

/// <summary>Reads the transcript pane by scrolling its virtualised list from top to bottom.</summary>
public static class PaneReader
{
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);

    /// <summary>Pause after each scroll step, per pass. The second pass is for pages that render slowly.</summary>
    private static readonly int[] PassDelaysMs = [150, 600];

    /// <summary>The rows now in the DOM, or null if the list is not on the page.</summary>
    public static async Task<PaneSnapshot?> SnapshotAsync(IPage page)
    {
        var json = await page.EvaluateAsync<string?>(PaneSelectors.SnapshotScript, PaneSelectors.AsArgument());
        return json is null ? null : JsonSerializer.Deserialize<PaneSnapshot>(json, Json);
    }

    public static Task ScrollAsync(IPage page, int top) =>
        page.EvaluateAsync(PaneSelectors.ScrollScript, new { scroll = PaneSelectors.ScrollContainer, top });

    /// <summary>
    /// Scrolls through the whole list and returns every row seen.
    /// The caller checks <see cref="ScrollMerger.IsComplete"/>.
    /// </summary>
    public static async Task<ScrollMerger> ReadAllAsync(IPage page, DateTime deadlineUtc, Action<string> log,
        CancellationToken ct = default)
    {
        var merger = new ScrollMerger();
        for (var pass = 0; pass < PassDelaysMs.Length && !merger.IsComplete; pass++)
        {
            if (pass > 0) log($"pane: pass {pass} saw {merger.SeenRows} of {merger.ExpectedRows} rows; reading again, slower");
            await ReadPassAsync(page, merger, PassDelaysMs[pass], deadlineUtc, ct);
        }

        log($"pane: saw {merger.SeenRows} of {merger.ExpectedRows?.ToString() ?? "an unknown number of"} rows");
        return merger;
    }

    private static async Task ReadPassAsync(IPage page, ScrollMerger merger, int delayMs, DateTime deadlineUtc,
        CancellationToken ct)
    {
        await ScrollAsync(page, 0);
        await Task.Delay(delayMs + 150, ct);

        var idleAtBottom = 0;
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            var snapshot = await SnapshotAsync(page) ?? throw new SpmException(ExitCode.Error,
                $"The transcript list is no longer on the page (selector: {PaneSelectors.ScrollContainer}).");

            var added = merger.Add(snapshot.Rows);
            if (merger.IsComplete) return;

            if (snapshot.AtBottom)
            {
                // The list may still be rendering its last rows.
                idleAtBottom = added == 0 ? idleAtBottom + 1 : 0;
                if (idleAtBottom >= 3) return;
            }

            if (DateTime.UtcNow > deadlineUtc)
            {
                throw new SpmException(ExitCode.Timeout,
                    $"Reading the transcript pane did not finish in time ({merger.SeenRows} of {merger.ExpectedRows} rows).");
            }

            await ScrollAsync(page, -1);
            await Task.Delay(delayMs, ct);
        }
    }
}
