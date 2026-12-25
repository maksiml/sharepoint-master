using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;

namespace SharePointMaster.Core.Segmentation;

/// <summary>
/// Decodes a video into small greyscale frames at a fixed rate, using ffmpeg. Every frame is
/// <see cref="Width"/> x <see cref="Height"/> bytes, one byte per pixel, whatever the source size.
/// </summary>
public static partial class FrameReader
{
    public const int Width = 480;
    public const int Height = 270;

    /// <summary>Frames per second the analysis samples.</summary>
    public const double Fps = 2;

    /// <summary>
    /// Calls <paramref name="onFrame"/> for each frame with its time in milliseconds from the start
    /// of the file. The buffer is reused; copy it to keep it. With <paramref name="fromMs"/> and
    /// <paramref name="toMs"/> only that range is decoded, and times stay relative to the file.
    /// Returns the source frame size and duration ffmpeg reported, each null if it did not say.
    /// </summary>
    public static async Task<VideoInfo> ReadAsync(string ffmpeg, string file,
        Action<long, byte[]> onFrame, long? fromMs = null, long? toMs = null, CancellationToken ct = default)
    {
        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        info.ArgumentList.Add("-nostdin");
        info.ArgumentList.Add("-hide_banner");
        if (fromMs is { } from)
        {
            info.ArgumentList.Add("-ss");
            info.ArgumentList.Add(Seconds(from));
        }

        if (toMs is { } to)
        {
            info.ArgumentList.Add("-to");
            info.ArgumentList.Add(Seconds(to));
        }

        info.ArgumentList.Add("-i");
        info.ArgumentList.Add(file);
        info.ArgumentList.Add("-vf");
        info.ArgumentList.Add($"fps={Fps.ToString(CultureInfo.InvariantCulture)},scale={Width}:{Height}:flags=area,format=gray");
        info.ArgumentList.Add("-an");
        info.ArgumentList.Add("-f");
        info.ArgumentList.Add("rawvideo");
        info.ArgumentList.Add("-");

        using var process = Process.Start(info)
            ?? throw new SpmException(ExitCode.Error, "Could not start ffmpeg.");
        var stderrTask = process.StandardError.ReadToEndAsync(ct);
        var stream = process.StandardOutput.BaseStream;
        var frame = new byte[Width * Height];
        long index = 0;
        var offset = fromMs ?? 0;

        try
        {
            while (true)
            {
                var read = 0;
                while (read < frame.Length)
                {
                    var n = await stream.ReadAsync(frame.AsMemory(read), ct);
                    if (n == 0) break;
                    read += n;
                }

                if (read < frame.Length) break;
                onFrame(offset + (long)Math.Round(index * 1000 / Fps), frame);
                index++;
            }
        }
        catch
        {
            try { process.Kill(entireProcessTree: true); } catch (InvalidOperationException) { }
            throw;
        }

        var stderr = await stderrTask;
        await process.WaitForExitAsync(ct);
        if (process.ExitCode != 0)
        {
            var tail = stderr.Length > 800 ? stderr[^800..] : stderr;
            throw new SpmException(ExitCode.Error, "ffmpeg could not read the video: " + tail.Trim());
        }

        var size = SizePattern().Match(stderr);
        var duration = DurationPattern().Match(stderr);
        return new VideoInfo(
            size.Success
                ? (int.Parse(size.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(size.Groups[2].Value, CultureInfo.InvariantCulture))
                : null,
            duration.Success
                ? (long)Math.Round(1000 * (int.Parse(duration.Groups[1].Value, CultureInfo.InvariantCulture) * 3600
                                           + int.Parse(duration.Groups[2].Value, CultureInfo.InvariantCulture) * 60
                                           + double.Parse(duration.Groups[3].Value, CultureInfo.InvariantCulture)))
                : null);
    }

    private static string Seconds(long ms) => (ms / 1000.0).ToString("0.###", CultureInfo.InvariantCulture);

    [GeneratedRegex(@"Stream #\S+.*?Video:.*?\b(\d{2,5})x(\d{2,5})\b")]
    private static partial Regex SizePattern();

    [GeneratedRegex(@"Duration: (\d+):(\d\d):(\d\d(?:\.\d+)?)")]
    private static partial Regex DurationPattern();
}

/// <summary>What ffmpeg said about the source: frame size and duration (of the whole file).</summary>
public sealed record VideoInfo((int Width, int Height)? Size, long? DurationMs);
