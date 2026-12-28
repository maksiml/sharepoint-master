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
    IReadOnlyList<ProbeRequest> Requests,
    string? PaneOnLoad,
    string? OpenAttempt,
    IReadOnlyList<ButtonState> TranscriptButtons,
    IReadOnlyList<ButtonState> TranscriptLabels,
    string? SideRail);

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
        string? paneOnLoad = null, openAttempt = null, sideRail = null;
        IReadOnlyList<ButtonState> buttons = [], labels = [];
        if (signedIn)
        {
            try
            {
                await page.Locator(PaneSelectors.Video).First
                    .WaitForAsync(new() { Timeout = Math.Min(45000, Navigation.RemainingMs(deadline)) });

                // Give a pane that opens by default time to show, then record how the Transcript
                // button looks before anything is clicked.
                var until = DateTime.UtcNow + TimeSpan.FromSeconds(15);
                while (!await PaneOpener.PaneVisibleAsync(page) && DateTime.UtcNow < until) await page.WaitForTimeoutAsync(500);
                var visible = await PaneOpener.PaneVisibleAsync(page);
                paneOnLoad = visible ? "open" : "closed";

                var candidates = await PaneOpener.FindAsync(page);
                buttons = [.. candidates.Select(c => c.State)];
                labels = await LabelsAsync(page);
                if (await SaveSideRailAsync(page, candidates, Path.Combine(outDir, "side-rail.html"), ct)) sideRail = "side-rail.html";

                openAttempt = (await PaneOpener.TryOpenAsync(page)).Result.ToString();
                log($"probe: pane {paneOnLoad} on load; {openAttempt}");
            }
            catch (TimeoutException)
            {
                log("probe: the player did not load");
            }
            catch (PlaywrightException ex)
            {
                log("probe: could not look at the Transcript button: " + BrowserSession.FirstLine(ex.Message));
            }

            try
            {
                await page.Locator(PaneSelectors.ScrollContainer).First
                    .WaitForAsync(new() { Timeout = Math.Max(1, Math.Min(30000, Navigation.RemainingMs(deadline))) });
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
                 })
        {
            matches[name] = await page.Locator(selector).CountAsync();
        }

        matches["transcriptButton"] = buttons.Count;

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
            [.. requests],
            paneOnLoad,
            openAttempt,
            buttons,
            labels,
            sideRail);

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

    /// <summary>
    /// Elements outside the transcript list whose label mentions "transcript", or whose own text is
    /// exactly "Transcript": the controls around the pane, whatever their role. If the button is
    /// renamed or loses its role, it shows up here. Only labels and attributes are kept.
    /// </summary>
    private static async Task<IReadOnlyList<ButtonState>> LabelsAsync(IPage page)
    {
        var json = await page.EvaluateAsync<string>("""
            (s) => {
              const out = [];
              for (const el of document.querySelectorAll('*')) {
                if (el.closest(s.scroll)) continue;
                const label = el.getAttribute('aria-label') || '';
                const own = [...el.childNodes].filter(n => n.nodeType === 3).map(n => n.textContent).join('').trim();
                if (!/transcript/i.test(label) && !/^transcript$/i.test(own)) continue;
                const r = el.getBoundingClientRect();
                const style = getComputedStyle(el);
                out.push({
                  tag: el.tagName.toLowerCase(), role: el.getAttribute('role'), label: label || null,
                  text: own.slice(0, 60) || null,
                  expanded: el.getAttribute('aria-expanded'), pressed: el.getAttribute('aria-pressed'),
                  selected: el.getAttribute('aria-selected'), checked: el.getAttribute('aria-checked'),
                  inPane: !!el.closest(s.pane),
                  visible: r.width > 0 && r.height > 0 && style.visibility !== 'hidden' && style.display !== 'none',
                });
                if (out.length >= 40) break;
              }
              return JSON.stringify(out);
            }
            """, new { scroll = PaneSelectors.ScrollContainer, pane = PaneSelectors.Pane });
        return JsonSerializer.Deserialize<List<ButtonState>>(json, new JsonSerializerOptions(JsonSerializerDefaults.Web))!;
    }

    /// <summary>
    /// Saves the markup of the side rail: the nearest container of the Transcript button (or, if
    /// none was found, of a visible element reading "Transcript" outside the pane) that holds at
    /// least three controls. Tokens are removed. Returns false if there was nothing to save.
    /// </summary>
    private static async Task<bool> SaveSideRailAsync(IPage page,
        IReadOnlyList<(ILocator Element, ButtonState State)> candidates, string path, CancellationToken ct)
    {
        const string RailScript = """
            (el) => {
              const controls = 'button, [role="menuitem"], [role="tab"], [role="menuitemcheckbox"], [role="switch"]';
              let node = el;
              for (let i = 0; i < 8 && node.parentElement; i++) {
                node = node.parentElement;
                if (node.querySelectorAll(controls).length >= 3) return node.outerHTML;
              }
              return el.outerHTML;
            }
            """;

        var index = PaneOpener.Pick([.. candidates.Select(c => c.State)]);
        ILocator? anchor = index >= 0 ? candidates[index].Element : null;
        if (anchor is null)
        {
            var text = page.GetByText(PaneSelectors.TranscriptButtonName, new() { Exact = true })
                .Filter(new() { Visible = true });
            if (await text.CountAsync() > 0) anchor = text.First;
        }

        if (anchor is null) return false;
        var html = await anchor.EvaluateAsync<string>(RailScript);
        if (html.Length > 200_000) html = html[..200_000];
        await File.WriteAllTextAsync(path, TokenPattern().Replace(html, "$1=REDACTED"), ct);
        return true;
    }

    /// <summary>Addresses carry tokens in their query; the path is enough to identify a request.</summary>
    private static string WithoutQuery(string url)
    {
        var i = url.IndexOf('?');
        return i < 0 ? url : url[..i];
    }
}
