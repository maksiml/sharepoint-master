using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;

namespace SharePointMaster.Core.Media;

/// <summary>
/// Finds ffmpeg and uses it to join the captured track streams into one MP4. The join is a
/// stream copy: no re-encoding, so it is fast and loses nothing.
/// </summary>
public static partial class Ffmpeg
{
    /// <summary>
    /// The length of <paramref name="file"/> as ffmpeg reports it, or null if it did not say.
    /// Uses ffmpeg itself (no ffprobe): with an input and no output it prints the input's
    /// description and exits with an error, which is expected here.
    /// </summary>
    public static async Task<TimeSpan?> DurationAsync(string ffmpeg, string file, CancellationToken ct = default)
    {
        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in new[] { "-nostdin", "-hide_banner", "-i", file }) info.ArgumentList.Add(arg);

        using var process = Process.Start(info) ?? throw new SpmException(ExitCode.Error, "Could not start ffmpeg.");
        var stdout = process.StandardOutput.ReadToEndAsync(ct);
        var stderr = await process.StandardError.ReadToEndAsync(ct);
        await stdout;
        await process.WaitForExitAsync(ct);
        return ParseDuration(stderr);
    }

    /// <summary>
    /// Reads the <c>Duration: hh:mm:ss.ff</c> ffmpeg prints for an input, or null if there is none
    /// (or it reads <c>N/A</c>). Parsed by hand so that lengths of a day or more are read right.
    /// </summary>
    public static TimeSpan? ParseDuration(string stderr)
    {
        var match = DurationPattern().Match(stderr);
        if (!match.Success) return null;
        var seconds = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) * 3600
                      + int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture) * 60
                      + double.Parse(match.Groups[3].Value, CultureInfo.InvariantCulture);
        return TimeSpan.FromMilliseconds(Math.Round(seconds * 1000));
    }

    [GeneratedRegex(@"Duration: (\d+):(\d\d):(\d\d(?:\.\d+)?)")]
    private static partial Regex DurationPattern();

    /// <summary>
    /// Returns the path to ffmpeg, or throws <see cref="ExitCode.DependencyMissing"/>.
    /// Looks at the <c>SPM_FFMPEG</c> environment variable, then <c>PATH</c>, then the place
    /// winget installs it.
    /// </summary>
    public static string Locate()
    {
        if (Environment.GetEnvironmentVariable("SPM_FFMPEG") is { Length: > 0 } fromEnv && File.Exists(fromEnv))
        {
            return fromEnv;
        }

        foreach (var candidate in Candidates())
        {
            if (File.Exists(candidate)) return candidate;
        }

        throw new SpmException(ExitCode.DependencyMissing,
            "ffmpeg was not found. Install it (for example 'winget install Gyan.FFmpeg'), "
            + "or set SPM_FFMPEG to the full path of ffmpeg.exe.");
    }

    private static IEnumerable<string> Candidates()
    {
        var exe = OperatingSystem.IsWindows() ? "ffmpeg.exe" : "ffmpeg";

        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator))
        {
            if (dir.Length > 0) yield return Path.Combine(dir, exe);
        }

        if (OperatingSystem.IsWindows())
        {
            var packages = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Microsoft", "WinGet", "Packages");
            if (Directory.Exists(packages))
            {
                IEnumerable<string> found;
                try { found = Directory.EnumerateFiles(packages, exe, SearchOption.AllDirectories); }
                catch (IOException) { found = []; }
                catch (UnauthorizedAccessException) { found = []; }
                foreach (var path in found) yield return path;
            }
        }
    }

    /// <summary>
    /// The ffmpeg arguments that join the <paramref name="trackFiles"/> into <paramref name="outPath"/>
    /// by copying every stream. Kept separate from running ffmpeg so it can be tested.
    /// </summary>
    public static IReadOnlyList<string> MuxArguments(IReadOnlyList<string> trackFiles, string outPath)
    {
        var args = new List<string> { "-y", "-nostdin" };
        foreach (var file in trackFiles) { args.Add("-i"); args.Add(file); }
        for (var i = 0; i < trackFiles.Count; i++) { args.Add("-map"); args.Add(i.ToString()); }
        args.Add("-c");
        args.Add("copy");
        args.Add("-movflags");
        args.Add("+faststart");
        args.Add(outPath);
        return args;
    }

    /// <summary>Joins the track files into one MP4. Throws if ffmpeg fails.</summary>
    public static async Task MuxAsync(string ffmpeg, IReadOnlyList<string> trackFiles, string outPath,
        CancellationToken ct = default)
    {
        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in MuxArguments(trackFiles, outPath)) info.ArgumentList.Add(arg);

        using var process = Process.Start(info)
            ?? throw new SpmException(ExitCode.Error, "Could not start ffmpeg.");
        var stderr = await process.StandardError.ReadToEndAsync(ct);
        await process.StandardOutput.ReadToEndAsync(ct);
        await process.WaitForExitAsync(ct);

        if (process.ExitCode != 0)
        {
            var tail = stderr.Length > 800 ? stderr[^800..] : stderr;
            throw new SpmException(ExitCode.Error, "ffmpeg could not join the video: " + tail.Trim());
        }
    }
}
