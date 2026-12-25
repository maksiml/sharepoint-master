using SharePointMaster.Core;
using SharePointMaster.Core.Media;

namespace SharePointMaster.Tests;

public class MediaTests
{
    [Theory]
    [InlineData("Weekly sync", "Weekly sync")]
    [InlineData("  Trimmed  ", "Trimmed")]
    [InlineData("a/b\\c:d*e?f", "a_b_c_d_e_f")]
    [InlineData("trailing.", "trailing")]
    [InlineData("", "video")]
    [InlineData(null, "video")]
    [InlineData("...", "video")]
    public void SafeFileName_removes_unsafe_characters(string? title, string expected) =>
        Assert.Equal(expected, MediaPaths.SafeFileName(title));

    [Fact]
    public void ResolveOutPath_defaults_to_title_in_current_directory()
    {
        var resolved = MediaPaths.ResolveOutPath(null, "Quarterly Review");
        Assert.Equal(Path.Combine(Directory.GetCurrentDirectory(), "Quarterly Review.mp4"), resolved);
    }

    [Fact]
    public void ResolveOutPath_adds_mp4_when_a_file_without_extension_is_given()
    {
        var resolved = MediaPaths.ResolveOutPath("meeting", "Title");
        Assert.Equal(Path.GetFullPath("meeting.mp4"), resolved);
    }

    [Fact]
    public void ResolveOutPath_keeps_an_explicit_file_name()
    {
        var resolved = MediaPaths.ResolveOutPath("clip.mp4", "Title");
        Assert.Equal(Path.GetFullPath("clip.mp4"), resolved);
    }

    [Fact]
    public void ResolveOutPath_puts_the_title_inside_a_directory_path()
    {
        var dir = "out" + Path.DirectorySeparatorChar;
        var resolved = MediaPaths.ResolveOutPath(dir, "My Talk");
        Assert.Equal(Path.Combine(Path.GetFullPath("out"), "My Talk.mp4"), resolved);
    }

    [Fact]
    public void MuxArguments_copies_every_track_and_maps_each_input()
    {
        var args = Ffmpeg.MuxArguments(["video.mp4", "audio.mp4"], "out.mp4");

        // Both files are inputs, each is mapped, streams are copied, and the output comes last.
        Assert.Equal(2, args.Count(a => a == "-i"));
        Assert.Contains("video.mp4", args);
        Assert.Contains("audio.mp4", args);
        Assert.Equal(["-map", "0"], Slice(args, "-map", 0));
        Assert.Equal(["-map", "1"], Slice(args, "-map", 1));
        Assert.Equal(["-c", "copy"], Slice(args, "-c", 0));
        Assert.Contains("+faststart", args);
        Assert.Equal("out.mp4", args[^1]);
    }

    // The nth occurrence of token and the argument that follows it.
    private static string[] Slice(IReadOnlyList<string> args, string token, int occurrence)
    {
        var seen = -1;
        for (var i = 0; i < args.Count - 1; i++)
        {
            if (args[i] == token && ++seen == occurrence) return [args[i], args[i + 1]];
        }

        return [];
    }

    [Fact]
    public void DependencyMissing_has_a_stable_name() =>
        Assert.Equal("dependency_missing", ExitCode.DependencyMissing.Name());
}
