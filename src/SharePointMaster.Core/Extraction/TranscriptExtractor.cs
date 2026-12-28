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

    /// <summary>How often to look for the Transcript button while the pane is closed.</summary>
    private static readonly TimeSpan LookInterval = TimeSpan.FromSeconds(1.5);

    /// <summary>
    /// How long after a click before clicking again, and how many clicks at most: a pane still
    /// rendering after a click must not be clicked closed again.
    /// </summary>
    private static readonly TimeSpan ClickInterval = TimeSpan.FromSeconds(6);

    private const int MaxClicks = 3;

    /// <summary>How long after the player loads a missing Transcript button is worth a log line.</summary>
    private static readonly TimeSpan MissingAfter = TimeSpan.FromSeconds(5);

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
        var lastAttempt = DateTime.MinValue;
        var lastClick = DateTime.MinValue;
        var clicks = 0;
        var buttonFound = false;
        var missingLogged = false;

        while (true)
        {
            ct.ThrowIfCancellationRequested();
            Navigation.ThrowIfBlocked(page);

            if (strategy == ExtractionStrategy.Network && capture.Entries is not null) return false;

            try
            {
                // A closed pane may keep its rows in the page, hidden: only a visible list counts.
                if (strategy != ExtractionStrategy.Network
                    && await PaneReader.SnapshotAsync(page) is { Rows.Count: > 0, ClientHeight: > 0 })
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

                // The pane may be closed on load; then the player does not fetch the transcript
                // either, so open it whatever the strategy. A few tries, spaced so that a pane
                // still rendering after a click is not clicked closed again.
                if (playerSeen is not null && clicks < MaxClicks
                    && DateTime.UtcNow - lastAttempt > LookInterval && DateTime.UtcNow - lastClick > ClickInterval)
                {
                    lastAttempt = DateTime.UtcNow;
                    var attempt = await PaneOpener.TryOpenAsync(page);
                    buttonFound |= attempt.Button is not null;
                    switch (attempt.Result)
                    {
                        case PaneOpenResult.Clicked:
                            clicks++;
                            lastClick = DateTime.UtcNow;
                            log($"pane: opened with the Transcript button ({attempt.Button!.Tag}, role {attempt.Button.Role ?? "none"})");
                            break;
                        // The side rail renders after the video; only a lasting absence is news.
                        case PaneOpenResult.ButtonNotFound when !missingLogged && DateTime.UtcNow - playerSeen > MissingAfter:
                            missingLogged = true;
                            log("pane: closed, and no Transcript button was found");
                            break;
                    }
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
                    var listing = capture.Listing;
                    if (listing is null && capture.Entries is { Count: > 0 })
                    {
                        // The player fetched the document itself: that too shows a transcript exists.
                        listing = new TranscriptListing(1, null);
                    }

                    throw NotShown(listing, buttonFound, clicks);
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

    /// <summary>
    /// The error when the player has loaded but no transcript showed within the grace period.
    /// It is <c>no_transcript</c> only without evidence of one; when the player's own listing
    /// says the recording has a transcript, the pane failed, which is an error to report.
    /// </summary>
    internal static SpmException NotShown(TranscriptListing? listing, bool buttonFound, int clicks)
    {
        if (listing is not { Count: > 0 })
        {
            return new SpmException(ExitCode.NoTranscript, "The player loaded, but no transcript is shown for this recording.");
        }

        var reason = clicks > 0
            ? "the Transcript button was clicked, but the pane did not show the transcript"
            : buttonFound
                ? "the transcript pane did not show it"
                : "the transcript pane is closed, and no Transcript button was found";
        return new SpmException(ExitCode.Error,
            $"The recording has a transcript, but {reason}. The player's page may have changed; "
            + "run 'spm probe <address>' and see transcriptButtons and side-rail.html in its output.");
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
