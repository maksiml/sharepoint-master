using System.Text.Json;
using Microsoft.Playwright;
using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Extraction;

namespace SharePointMaster.Core.Media;

public sealed record VideoOptions(
    string Url,
    string? OutPath,
    TimeSpan Timeout,
    double PlaybackRate = 16,
    Action<string>? Log = null);

public sealed record VideoResult(
    string Out,
    string? Title,
    double DurationSeconds,
    long Bytes,
    int VideoFragments,
    int AudioFragments);

/// <summary>
/// Downloads a meeting recording's video by playing it and capturing the decrypted fragments the
/// Stream player hands to the browser's media engine, then joining them into one MP4 with ffmpeg.
/// This is the transcoded rendition the player streams, not the original uploaded file.
/// </summary>
public static class VideoDownloader
{
    private static readonly TimeSpan DrainInterval = TimeSpan.FromMilliseconds(500);
    private static readonly TimeSpan StallBeforeNudge = TimeSpan.FromSeconds(4);
    private static readonly TimeSpan ProgressEvery = TimeSpan.FromSeconds(3);

    public static async Task<VideoResult> DownloadAsync(BrowserSession session, VideoOptions options,
        CancellationToken ct = default)
    {
        var log = options.Log ?? (_ => { });
        var deadline = DateTime.UtcNow + options.Timeout;

        // Fail before the long capture if we cannot join the result afterwards.
        var ffmpeg = Ffmpeg.Locate();

        var page = session.Page;
        await page.AddInitScriptAsync(MediaCaptureScript.Hook);

        await Navigation.GoToAsync(page, options.Url, deadline, log, ct);
        await WaitForPlayerAsync(page, deadline, ct);

        // The <video> element appears before its metadata; wait for a settled length.
        var duration = await WaitForDurationAsync(page, deadline, ct);
        var title = await TitleAsync(page);
        var workDir = Path.Combine(Path.GetTempPath(), "spm-video-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(workDir);

        try
        {
            var (bytes, counts) = await CaptureAsync(page, duration, options.PlaybackRate, workDir, deadline, log, ct);
            if (bytes == 0)
            {
                throw new SpmException(ExitCode.Error, "No video fragments were captured.");
            }

            var mimes = await page.EvaluateAsync<string[]>("() => window.__spmCap.mimes");
            var trackFiles = Enumerable.Range(0, mimes.Length)
                .Where(i => counts.ContainsKey(i))
                .Select(i => Path.Combine(workDir, $"track{i}.mp4"))
                .ToList();

            var outPath = MediaPaths.ResolveOutPath(options.OutPath, title);
            Directory.CreateDirectory(Path.GetDirectoryName(outPath)!);
            log($"video: joining {trackFiles.Count} track(s) with ffmpeg");
            await Ffmpeg.MuxAsync(ffmpeg, trackFiles, outPath, ct);

            return new VideoResult(
                outPath, title, duration, new FileInfo(outPath).Length,
                CountFor(mimes, counts, "video"), CountFor(mimes, counts, "audio"));
        }
        finally
        {
            TryDeleteDir(workDir);
        }
    }

    private static async Task<(long Bytes, Dictionary<int, int> Counts)> CaptureAsync(IPage page, double duration,
        double rate, string workDir, DateTime deadline, Action<string> log, CancellationToken ct)
    {
        var streams = new Dictionary<int, FileStream>();
        var counts = new Dictionary<int, int>();
        long bytes = 0;

        async Task Drain()
        {
            var json = await page.EvaluateAsync<string>(MediaCaptureScript.Drain);
            using var doc = JsonDocument.Parse(json);
            foreach (var element in doc.RootElement.EnumerateArray())
            {
                var index = element.GetProperty("i").GetInt32();
                var data = Convert.FromBase64String(element.GetProperty("b").GetString()!);
                if (!streams.TryGetValue(index, out var stream))
                {
                    streams[index] = stream = File.Create(Path.Combine(workDir, $"track{index}.mp4"));
                }

                await stream.WriteAsync(data, ct);
                counts[index] = counts.GetValueOrDefault(index) + 1;
                bytes += data.Length;
            }
        }

        try
        {
            await page.EvaluateAsync(MediaCaptureScript.Play, rate);

            var lastEnd = 0.0;
            var lastProgressAt = DateTime.UtcNow;
            var lastLogAt = DateTime.MinValue;

            while (true)
            {
                ct.ThrowIfCancellationRequested();
                Navigation.ThrowIfBlocked(page);
                await Task.Delay(DrainInterval, ct);
                await Drain();

                var state = ReadState(await page.EvaluateAsync<string>(MediaCaptureScript.State));
                var end = state.End;

                if (end > lastEnd + 0.01)
                {
                    lastEnd = end;
                    lastProgressAt = DateTime.UtcNow;
                }

                if (DateTime.UtcNow - lastLogAt > ProgressEvery)
                {
                    log($"video: buffered {end:F0}s of {duration:F0}s ({Math.Min(100, end / duration * 100):F0}%)");
                    lastLogAt = DateTime.UtcNow;
                }

                if (end >= duration - 0.5)
                {
                    // Let any last fragments land, then drain once more.
                    await Task.Delay(DrainInterval, ct);
                    await Drain();
                    break;
                }

                if (DateTime.UtcNow > deadline)
                {
                    throw new SpmException(ExitCode.Timeout,
                        $"The video did not finish downloading in time (reached {end:F0}s of {duration:F0}s).");
                }

                if (state.Paused || DateTime.UtcNow - lastProgressAt > StallBeforeNudge)
                {
                    await page.EvaluateAsync(MediaCaptureScript.Advance, Math.Min(end, duration));
                    lastProgressAt = DateTime.UtcNow;
                }
            }

            log($"video: captured {bytes:N0} bytes");
            return (bytes, counts);
        }
        finally
        {
            foreach (var stream in streams.Values) await stream.DisposeAsync();
        }
    }

    private static async Task<double> WaitForDurationAsync(IPage page, DateTime deadline, CancellationToken ct)
    {
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            Navigation.ThrowIfBlocked(page);

            var state = ReadState(await page.EvaluateAsync<string>(MediaCaptureScript.State));
            if (state.Unsupported)
            {
                throw new SpmException(ExitCode.Error,
                    "This browser did not use Media Source Extensions for the video, so it could not be captured.");
            }

            if (state.Duration is { } d && d > 0 && !double.IsNaN(d) && !double.IsInfinity(d))
            {
                return d;
            }

            if (DateTime.UtcNow > deadline)
            {
                throw new SpmException(ExitCode.Timeout, "The video length did not become known in time.");
            }

            await Task.Delay(400, ct);
        }
    }

    private static async Task WaitForPlayerAsync(IPage page, DateTime deadline, CancellationToken ct)
    {
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            Navigation.ThrowIfBlocked(page);

            try
            {
                if (await page.Locator(PaneSelectors.Video).CountAsync() > 0) return;
                if (await page.GetByText(PaneSelectors.UnavailableText).CountAsync() > 0)
                {
                    throw new SpmException(ExitCode.AccessDenied,
                        "The recording does not exist, or the signed-in user may not view it.");
                }
            }
            catch (PlaywrightException)
            {
                // The page navigated under us; look again.
            }

            if (DateTime.UtcNow > deadline)
            {
                throw new SpmException(ExitCode.Timeout, "The video player did not load in time.");
            }

            await Task.Delay(400, ct);
        }
    }

    private static int CountFor(string[] mimes, Dictionary<int, int> counts, string kind) =>
        counts.Where(pair => mimes.ElementAtOrDefault(pair.Key)?.StartsWith(kind, StringComparison.OrdinalIgnoreCase) == true)
            .Sum(pair => pair.Value);

    private sealed record PlayerState(double? Duration, double End, bool Paused, bool Unsupported);

    private static PlayerState ReadState(string json)
    {
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        double? duration = root.TryGetProperty("duration", out var d) && d.ValueKind == JsonValueKind.Number
            ? d.GetDouble() : null;
        return new PlayerState(
            duration,
            root.TryGetProperty("end", out var e) && e.ValueKind == JsonValueKind.Number ? e.GetDouble() : 0,
            root.TryGetProperty("paused", out var p) && p.ValueKind == JsonValueKind.True,
            root.TryGetProperty("unsupported", out var u) && u.ValueKind == JsonValueKind.True);
    }

    private static void TryDeleteDir(string dir)
    {
        try { if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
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
