using System.Diagnostics;
using System.Globalization;

namespace SharePointMaster.Core.Media;

/// <summary>Cuts a time range out of a video file with ffmpeg.</summary>
public static class Clipper
{
    /// <summary>
    /// Parses a time given as seconds (<c>83.5</c>), <c>mm:ss</c> or <c>hh:mm:ss</c>, each with
    /// optional fractions of a second. Returns null if the text is not a time.
    /// </summary>
    public static TimeSpan? ParseTime(string text)
    {
        var parts = text.Trim().Split(':');
        if (parts.Length is < 1 or > 3) return null;
        double total = 0;
        for (var i = 0; i < parts.Length; i++)
        {
            var last = i == parts.Length - 1;
            if (!double.TryParse(parts[i], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var value)) return null;
            if (!last && value != Math.Floor(value)) return null;
            if (i > 0 && value >= 60) return null;
            total = total * 60 + value;
        }

        return TimeSpan.FromSeconds(total);
    }

    /// <summary>
    /// The ffmpeg arguments for the clip. By default the clip is re-encoded, so it starts and ends
    /// exactly where asked; with <paramref name="copy"/> the streams are copied, which is fast but
    /// starts at the keyframe before <paramref name="from"/>.
    /// </summary>
    public static IReadOnlyList<string> Arguments(string input, TimeSpan from, TimeSpan to, string output, bool copy)
    {
        var args = new List<string>
        {
            "-y", "-nostdin", "-v", "error",
            "-ss", Seconds(from), "-i", input, "-t", Seconds(to - from),
        };
        if (copy)
        {
            args.AddRange(["-c", "copy", "-avoid_negative_ts", "make_zero"]);
        }
        else
        {
            // The AAC encoder's default coder (twoloop) never finishes on some meeting audio (seen
            // with ffmpeg 9.1 on a mock recording); the fast coder does, and is ample for speech.
            args.AddRange(["-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-c:a", "aac", "-aac_coder", "fast"]);
        }

        args.AddRange(["-movflags", "+faststart", output]);
        return args;
    }

    public static async Task ClipAsync(string input, TimeSpan from, TimeSpan to, string output, bool copy,
        CancellationToken ct = default)
    {
        if (!File.Exists(input)) throw new SpmException(ExitCode.Usage, $"The file '{input}' does not exist.");
        if (to <= from) throw new SpmException(ExitCode.Usage, "--to must be later than --from.");
        var ffmpeg = Ffmpeg.Locate();

        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in Arguments(input, from, to, output, copy)) info.ArgumentList.Add(arg);

        using var process = Process.Start(info) ?? throw new SpmException(ExitCode.Error, "Could not start ffmpeg.");
        string stderr;
        try
        {
            var stdoutTask = process.StandardOutput.ReadToEndAsync(ct);
            stderr = await process.StandardError.ReadToEndAsync(ct);
            await stdoutTask;
            await process.WaitForExitAsync(ct);
        }
        catch
        {
            try { process.Kill(entireProcessTree: true); } catch (InvalidOperationException) { }
            throw;
        }

        if (process.ExitCode != 0)
        {
            var tail = stderr.Length > 800 ? stderr[^800..] : stderr;
            throw new SpmException(ExitCode.Error, "ffmpeg could not cut the clip: " + tail.Trim());
        }
    }

    private static string Seconds(TimeSpan time) => time.TotalSeconds.ToString("0.###", CultureInfo.InvariantCulture);
}
