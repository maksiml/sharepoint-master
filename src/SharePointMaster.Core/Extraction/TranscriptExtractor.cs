using Microsoft.Playwright;
using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Extraction;

public enum ExtractionStrategy
{
    /// <summary>Read the pane; use the network capture only if that fails.</summary>
    Auto,
    Dom,
    Network,
}

public sealed record ExtractOptions(
    string Url,
    TimeSpan Timeout,
    ExtractionStrategy Strategy = ExtractionStrategy.Auto,
    Action<string>? Log = null);

/// <summary>Opens a recording and returns its transcript.</summary>
public static class TranscriptExtractor
{
    /// <summary>
    /// How long after the player has loaded the transcript may take to appear
    /// before the recording counts as having none.
    /// </summary>
    private static readonly TimeSpan PaneGrace = TimeSpan.FromSeconds(25);

    public static async Task<Transcript> ExtractAsync(IPage page, ExtractOptions options, CancellationToken ct = default)
    {
        var log = options.Log ?? (_ => { });
        var deadline = DateTime.UtcNow + options.Timeout;

        var capture = NetworkCapture.Attach(page, log);
        await Navigation.GoToAsync(page, options.Url, deadline, log, ct);

        var paneReady = await WaitForTranscriptAsync(page, capture, options.Strategy, deadline, log, ct);

        IReadOnlyList<TranscriptEntry>? entries = null;
        var strategy = "dom";
        string? paneProblem = null;

        if (paneReady)
        {
            try
            {
                var merger = await PaneReader.ReadAllAsync(page, deadline, log, ct);
                if (merger.IsComplete || merger.ExpectedRows is null)
                {
                    entries = merger.Build();
                }
                else
                {
                    paneProblem = $"the pane showed {merger.SeenRows} of {merger.ExpectedRows} rows";
                }
            }
            catch (SpmException ex) when (ex.Code is ExitCode.Error or ExitCode.Timeout
                                          && options.Strategy == ExtractionStrategy.Auto)
            {
                paneProblem = ex.Message;
            }
            catch (PlaywrightException ex) when (options.Strategy == ExtractionStrategy.Auto)
            {
                paneProblem = BrowserSession.FirstLine(ex.Message);
            }
        }

        if (entries is null)
        {
            if (options.Strategy == ExtractionStrategy.Dom)
            {
                throw new SpmException(ExitCode.Error, "Could not read the transcript pane: " + paneProblem + ".");
            }

            if (paneProblem is not null) log($"pane: {paneProblem}; using the network capture");
            await capture.SettleAsync(TimeSpan.FromSeconds(5));
            entries = capture.Entries;
            strategy = "network";

            if (entries is null)
            {
                throw new SpmException(ExitCode.Error,
                    "Could not read the transcript: " + (paneProblem ?? "the pane was not available")
                    + ", and the player's transcript request was not seen.");
            }
        }

        if (entries.Count == 0)
        {
            throw new SpmException(ExitCode.NoTranscript, "The transcript of this recording is empty.");
        }

        return new Transcript(
            options.Url,
            await TitleAsync(page),
            capture.Listing?.Language,
            strategy,
            entries);
    }

    /// <summary>
    /// Waits until the transcript can be read. Returns true if the pane has rows,
    /// false if only the network capture is available.
    /// </summary>
    private static async Task<bool> WaitForTranscriptAsync(IPage page, NetworkCapture capture,
        ExtractionStrategy strategy, DateTime deadline, Action<string> log, CancellationToken ct)
    {
        DateTime? playerSeen = null;
        var lastClick = DateTime.MinValue;

        while (true)
        {
            ct.ThrowIfCancellationRequested();
            Navigation.ThrowIfBlocked(page);

            if (strategy == ExtractionStrategy.Network && capture.Entries is not null) return false;

            try
            {
                if (strategy != ExtractionStrategy.Network
                    && await PaneReader.SnapshotAsync(page) is { Rows.Count: > 0 })
                {
                    log("pane: transcript list is on the page");
                    return true;
                }

                if (playerSeen is null && await page.Locator(PaneSelectors.Video).CountAsync() > 0)
                {
                    playerSeen = DateTime.UtcNow;
                    log("player loaded");
                }

                if (playerSeen is null && await page.GetByText(PaneSelectors.UnavailableText).CountAsync() > 0)
                {
                    throw new SpmException(ExitCode.AccessDenied,
                        "The recording does not exist, or the signed-in user may not view it.");
                }

                if (playerSeen is not null && DateTime.UtcNow - lastClick > TimeSpan.FromSeconds(4)
                    && await OpenPaneAsync(page))
                {
                    lastClick = DateTime.UtcNow;
                    log("pane: opened with the Transcript button");
                }
            }
            catch (PlaywrightException)
            {
                // The page navigated under us; look again.
            }

            if (playerSeen is not null)
            {
                if (capture.Listing is { Count: 0 })
                {
                    throw new SpmException(ExitCode.NoTranscript, "This recording has no transcript.");
                }

                if (DateTime.UtcNow - playerSeen > PaneGrace)
                {
                    if (strategy != ExtractionStrategy.Dom && capture.Entries is not null) return false;
                    throw new SpmException(ExitCode.NoTranscript,
                        "The player loaded, but no transcript is shown for this recording.");
                }
            }

            if (DateTime.UtcNow > deadline)
            {
                if (strategy != ExtractionStrategy.Dom && capture.Entries is not null) return false;
                throw new SpmException(ExitCode.Timeout, playerSeen is null
                    ? "The player did not load in time."
                    : "The transcript did not load in time.");
            }

            await Task.Delay(400, ct);
        }
    }

    /// <summary>Clicks the Transcript button if the pane is closed. Returns true if it clicked.</summary>
    private static async Task<bool> OpenPaneAsync(IPage page)
    {
        var button = page.Locator(PaneSelectors.TranscriptButton).First;
        if (await button.CountAsync() == 0) return false;
        if (await button.GetAttributeAsync("aria-expanded") == "true") return false;

        await button.ClickAsync(new() { Timeout = 3000 });
        return true;
    }

    private static async Task<string?> TitleAsync(IPage page)
    {
        var title = (await page.TitleAsync()).Trim();
        if (title.Length == 0) return null;

        var extension = Path.GetExtension(title);
        return extension.Length is > 1 and <= 5 && extension.Skip(1).All(char.IsLetterOrDigit)
            ? title[..^extension.Length]
            : title;
    }
}
