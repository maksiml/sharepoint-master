namespace SharePointMaster.Core.Media;

public static class MediaPaths
{
    /// <summary>Turns a recording title into a safe file name (without extension).</summary>
    public static string SafeFileName(string? title)
    {
        var name = (title ?? "").Trim();
        if (name.Length == 0) return "video";

        var invalid = Path.GetInvalidFileNameChars();
        var cleaned = new string(name.Select(c => Array.IndexOf(invalid, c) >= 0 ? '_' : c).ToArray())
            .Trim().TrimEnd('.');
        return cleaned.Length == 0 ? "video" : cleaned;
    }

    /// <summary>
    /// Resolves where the video is written. With no path given, it is <c>&lt;title&gt;.mp4</c> in the
    /// current directory. A path to an existing directory, or one ending in a separator, gets the
    /// title name inside it. A ".mp4" extension is added when missing.
    /// </summary>
    public static string ResolveOutPath(string? outPath, string? title)
    {
        var fileName = SafeFileName(title) + ".mp4";

        if (string.IsNullOrWhiteSpace(outPath))
        {
            return Path.GetFullPath(fileName);
        }

        var full = Path.GetFullPath(outPath);
        var endsWithSeparator = outPath.EndsWith(Path.DirectorySeparatorChar)
                                || outPath.EndsWith(Path.AltDirectorySeparatorChar);
        if (endsWithSeparator || Directory.Exists(full))
        {
            return Path.Combine(full, fileName);
        }

        return Path.HasExtension(full) ? full : full + ".mp4";
    }
}
