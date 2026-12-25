using System.Collections.Concurrent;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Playwright;
using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Extraction;
using SharePointMaster.Core.Formatting;

namespace SharePointMaster.Core.Diagnostics;

public sealed record ProbeListState(int RowsInDom, int? FirstPosition, int? LastPosition, int? SetSize,
    double ScrollTop, double ClientHeight, double ScrollHeight);

public sealed record ProbeRequest(int Status, string Method, string Url, string? ContentType, int? Length, string? File);

public sealed record ProbeResult(
    string Out,
    string Mode,
    string FinalUrl,
    string? Title,
    bool SignedIn,
    IReadOnlyList<string> Hops,
    bool PlayerLoaded,
    bool PaneFound,
    IReadOnlyDictionary<string, int> SelectorMatches,
    ProbeListState? Before,
    ProbeListState? AfterScroll,
    bool? Virtualised,
    IReadOnlyList<ProbeRequest> Requests);

/// <summary>
/// Diagnostic: opens a recording and records how its transcript pane is built and what the player requests.
/// The output contains meeting content and is written outside any repository.
/// </summary>
public static partial class Probe
{
    [GeneratedRegex(@"(AuthToken|access_token|tempauth)=[^""&\s]+", RegexOptions.IgnoreCase)]
    private static partial Regex TokenPattern();

    public static async Task<ProbeResult> RunAsync(BrowserSession session, string url, string outDir,
        TimeSpan timeout, Action<string> log, CancellationToken ct = default)
    {
        Directory.CreateDirectory(outDir);
        var page = session.Page;
        var deadline = DateTime.UtcNow + timeout;

        var hops = new List<string>();
        page.FrameNavigated += (_, frame) =>
        {
            if (frame == page.MainFrame && Uri.TryCreate(frame.Url, UriKind.Absolute, out var uri))
            {
                var hop = uri.Host + uri.AbsolutePath;
                lock (hops)
                {
                    if (hops.Count == 0 || hops[^1] != hop) hops.Add(hop);
                }
            }
        };

        var requests = new ConcurrentQueue<ProbeRequest>();
        var pending = new ConcurrentBag<Task>();
        var fileNumber = 0;
        page.Response += (_, response) =>
        {
            if (response.Url.Contains("transcript", StringComparison.OrdinalIgnoreCase))
            {
                pending.Add(RecordAsync(response));
            }
        };

        async Task RecordAsync(IResponse response)
        {
            string? file = null;
            int? length = null;
            try
            {
                var body = await response.BodyAsync();
                length = body.Length;
                file = $"response-{Interlocked.Increment(ref fileNumber)}.bin";
                await File.WriteAllBytesAsync(Path.Combine(outDir, file), body, ct);
            }
            catch (PlaywrightException)
            {
            }

            response.Headers.TryGetValue("content-type", out var contentType);
            requests.Enqueue(new ProbeRequest(response.Status, response.Request.Method,
                WithoutQuery(response.Url), contentType, length, file));
        }

        var signedIn = true;
        try
        {
            await Navigation.GoToAsync(page, url, deadline, log, ct);
        }
        catch (SpmException ex) when (ex.Code is ExitCode.AuthRequired or ExitCode.AccessDenied)
        {
            signedIn = ex.Code != ExitCode.AuthRequired;
            log("probe: " + ex.Message);
        }

        var paneFound = false;
        if (signedIn)
        {
            try
            {
                await page.Locator(PaneSelectors.ScrollContainer).First
                    .WaitForAsync(new() { Timeout = Math.Min(45000, Navigation.RemainingMs(deadline)) });
                paneFound = true;
                await page.WaitForTimeoutAsync(2000);
            }
            catch (TimeoutException)
            {
                log("probe: the transcript list did not appear");
            }
        }

        ProbeListState? before = null, after = null;
        if (paneFound)
        {
            before = await ListStateAsync(page);
            await SavePaneAsync(page, Path.Combine(outDir, "pane-before.html"), ct);
            await PaneReader.ScrollAsync(page, -1);
            await page.WaitForTimeoutAsync(1000);
            after = await ListStateAsync(page);
            await SavePaneAsync(page, Path.Combine(outDir, "pane-after-scroll.html"), ct);
        }

        var matches = new Dictionary<string, int>();
        foreach (var (name, selector) in new[]
                 {
                     ("video", PaneSelectors.Video),
                     ("pane", PaneSelectors.Pane),
                     ("scrollContainer", PaneSelectors.ScrollContainer),
                     ("row", PaneSelectors.Row),
                     ("speechText", PaneSelectors.SpeechText),
                     ("listItem", PaneSelectors.ListItem),
                     ("speaker", PaneSelectors.Speaker),
                     ("timestamp", PaneSelectors.Timestamp),
                     ("transcriptButton", PaneSelectors.TranscriptButton),
                 })
        {
            matches[name] = await page.Locator(selector).CountAsync();
        }

        try
        {
            await page.ScreenshotAsync(new() { Path = Path.Combine(outDir, "screenshot.png") });
        }
        catch (PlaywrightException ex)
        {
            log("probe: no screenshot: " + BrowserSession.FirstLine(ex.Message));
        }

        try
        {
            await Task.WhenAll(pending.ToArray()).WaitAsync(TimeSpan.FromSeconds(5), ct);
        }
        catch (TimeoutException)
        {
        }

        string[] hopList;
        lock (hops) hopList = [.. hops];

        var result = new ProbeResult(
            outDir,
            session.Mode.ToString().ToLowerInvariant(),
            WithoutQuery(page.Url),
            await page.TitleAsync(),
            signedIn,
            hopList,
            matches["video"] > 0,
            paneFound,
            matches,
            before,
            after,
            before is { SetSize: { } size } ? before.RowsInDom < size : null,
            [.. requests]);

        await File.WriteAllTextAsync(Path.Combine(outDir, "summary.json"),
            JsonSerializer.Serialize(result, TranscriptFormatter.JsonOptions), ct);
        return result;
    }

    private static async Task<ProbeListState?> ListStateAsync(IPage page)
    {
        var snapshot = await PaneReader.SnapshotAsync(page);
        if (snapshot is null) return null;

        var positions = snapshot.Rows.Where(r => r.Position is not null).Select(r => r.Position!.Value).ToList();
        return new ProbeListState(
            snapshot.Rows.Count,
            positions.Count > 0 ? positions.Min() : null,
            positions.Count > 0 ? positions.Max() : null,
            snapshot.Rows.Select(r => r.SetSize).FirstOrDefault(s => s is not null),
            snapshot.ScrollTop,
            snapshot.ClientHeight,
            snapshot.ScrollHeight);
    }

    private static async Task SavePaneAsync(IPage page, string path, CancellationToken ct)
    {
        var pane = page.Locator(PaneSelectors.Pane).First;
        var html = await pane.CountAsync() > 0
            ? await pane.EvaluateAsync<string>("e => e.outerHTML")
            : await page.Locator(PaneSelectors.ScrollContainer).First.EvaluateAsync<string>("e => e.outerHTML");

        // Markup carries short-lived tokens, for example in the addresses of profile pictures.
        await File.WriteAllTextAsync(path, TokenPattern().Replace(html, "$1=REDACTED"), ct);
    }

    /// <summary>Addresses carry tokens in their query; the path is enough to identify a request.</summary>
    private static string WithoutQuery(string url)
    {
        var i = url.IndexOf('?');
        return i < 0 ? url : url[..i];
    }
}
