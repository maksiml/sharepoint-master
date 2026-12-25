using System.Collections.Concurrent;
using Microsoft.Playwright;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Extraction;

/// <summary>
/// Keeps what the player itself loads about the transcript: the list of transcripts of the recording,
/// and the transcript document. Must be attached before navigation.
/// </summary>
public sealed class NetworkCapture
{
    private readonly ConcurrentBag<Task> _pending = [];
    private readonly Action<string> _log;
    private volatile IReadOnlyList<TranscriptEntry>? _entries;
    private volatile TranscriptListing? _listing;

    private NetworkCapture(Action<string> log) => _log = log;

    /// <summary>The entries of the transcript document, once the player has loaded it.</summary>
    public IReadOnlyList<TranscriptEntry>? Entries => _entries;

    /// <summary>The transcripts the recording has, once the player has asked.</summary>
    public TranscriptListing? Listing => _listing;

    public static NetworkCapture Attach(IPage page, Action<string> log)
    {
        var capture = new NetworkCapture(log);
        page.Response += (_, response) =>
        {
            if (IsCandidate(response.Url) && response.Status == 200)
            {
                capture._pending.Add(capture.ReadAsync(response));
            }
        };
        return capture;
    }

    /// <summary>True for addresses under <c>v2.1/drives/…/items/…</c> that mention transcripts.</summary>
    public static bool IsCandidate(string url) =>
        url.Contains("/drives/", StringComparison.OrdinalIgnoreCase)
        && url.Contains("/items/", StringComparison.OrdinalIgnoreCase)
        && url.Contains("transcripts", StringComparison.OrdinalIgnoreCase);

    /// <summary>Waits, for a limited time, until the responses seen so far have been read.</summary>
    public async Task SettleAsync(TimeSpan limit)
    {
        try
        {
            await Task.WhenAll(_pending.ToArray()).WaitAsync(limit);
        }
        catch (TimeoutException)
        {
        }
    }

    private async Task ReadAsync(IResponse response)
    {
        string body;
        try
        {
            body = await response.TextAsync();
        }
        catch (PlaywrightException)
        {
            // Bodies served from the browser cache or already discarded cannot be read.
            return;
        }

        if (StreamTranscriptParser.TryParseListing(body) is { } listing)
        {
            _listing = listing;
            _log($"network: recording has {listing.Count} transcript(s)");
        }
        else if (StreamTranscriptParser.TryParse(body) is { } entries)
        {
            _entries = entries;
            _log($"network: transcript document with {entries.Count} entries");
        }
    }
}
