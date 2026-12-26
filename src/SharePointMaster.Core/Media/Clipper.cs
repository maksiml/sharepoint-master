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
            // Exactly the first video and (if any) the first audio stream; never let ffmpeg choose.
            "-map", "0:v:0", "-map", "0:a:0?",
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

    /// <summary>The most a clip may fall short of its range (frame and fragment boundaries).</summary>
    public static readonly TimeSpan Shortfall = TimeSpan.FromSeconds(1);

    /// <summary>
    /// Cuts <paramref name="from"/>-<paramref name="to"/> out of <paramref name="input"/> into
    /// <paramref name="output"/>. An end past the end of the input is clamped to it. The clip is
    /// written beside <paramref name="output"/> first and moved into place only once its length
    /// is confirmed, so a failed cut never leaves a short file behind.
    /// </summary>
    public static async Task<ClipResult> ClipAsync(string input, TimeSpan from, TimeSpan to, string output, bool copy,
        CancellationToken ct = default)
    {
        if (!File.Exists(input)) throw new SpmException(ExitCode.Usage, $"The file '{input}' does not exist.");
        if (to <= from) throw new SpmException(ExitCode.Usage, "--to must be later than --from.");
        var ffmpeg = Ffmpeg.Locate();

        if (await Ffmpeg.DurationAsync(ffmpeg, input, ct) is { } length)
        {
            if (from >= length)
            {
                throw new SpmException(ExitCode.Usage, $"--from is past the end of the video ({length:hh\\:mm\\:ss\\.fff}).");
            }

            if (to > length) to = length;
        }

        var partial = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(output))!,
            $"{Path.GetFileNameWithoutExtension(output)}.spm-{Guid.NewGuid():N}.mp4");
        try
        {
            await RunAsync(ffmpeg, Arguments(input, from, to, partial, copy), ct);

            var written = await Ffmpeg.DurationAsync(ffmpeg, partial, ct)
                ?? throw new SpmException(ExitCode.Error, "ffmpeg wrote a clip whose length could not be read.");
            CheckLength(written, from, to);

            File.Move(partial, output, overwrite: true);
            return new ClipResult(from, to, written);
        }
        finally
        {
            try { if (File.Exists(partial)) File.Delete(partial); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    /// <summary>
    /// Throws unless a clip of <paramref name="written"/> covers <paramref name="from"/>-<paramref name="to"/>.
    /// With <c>--copy</c> the clip starts at the keyframe before the start, so it may be longer, but
    /// it is never meant to be shorter.
    /// </summary>
    public static void CheckLength(TimeSpan written, TimeSpan from, TimeSpan to)
    {
        if (written < to - from - Shortfall)
        {
            throw new SpmException(ExitCode.Error,
                $"The clip came out {written:hh\\:mm\\:ss\\.fff} long, but {to - from:hh\\:mm\\:ss\\.fff} was asked for.");
        }
    }

    private static async Task RunAsync(string ffmpeg, IReadOnlyList<string> arguments, CancellationToken ct)
    {
        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in arguments) info.ArgumentList.Add(arg);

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

/// <summary>The range that was cut (the end clamped to the input) and the length of the clip written.</summary>
public sealed record ClipResult(TimeSpan From, TimeSpan To, TimeSpan Written);
