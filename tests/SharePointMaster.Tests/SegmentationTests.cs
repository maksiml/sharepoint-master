using SharePointMaster.Core;
using SharePointMaster.Core.Formatting;
using SharePointMaster.Core.Media;
using SharePointMaster.Core.Model;
using SharePointMaster.Core.Segmentation;

namespace SharePointMaster.Tests;

public class SegmentClassifierTests
{
    private static FrameFeatures Camera(long t) =>
        new(t, FullRightFill: 1, StripLowBlack: 0, Edge: 0.014, DominantShare: 0.62, NonBlack: 1, DiffFrac: 0.01, DiffLow: 0.02, DiffBox: 0.3);

    private static FrameFeatures Slide(long t, double diffFrac = 0) =>
        new(t, FullRightFill: 0, StripLowBlack: 1, Edge: 0.05, DominantShare: 0.9, NonBlack: 1, DiffFrac: diffFrac, DiffLow: diffFrac, DiffBox: diffFrac > 0 ? 0.9 : 0);

    private static FrameFeatures DemoFrame(long t, bool active) =>
        new(t, FullRightFill: 0, StripLowBlack: 1, Edge: 0.09, DominantShare: 0.6, NonBlack: 1,
            DiffFrac: active ? 0.001 : 0, DiffLow: active ? 0.001 : 0, DiffBox: active ? 0.02 : 0);

    private static List<FrameFeatures> Build(params (int Seconds, Func<long, int, FrameFeatures> Make)[] parts)
    {
        var frames = new List<FrameFeatures>();
        foreach (var (seconds, make) in parts)
        {
            for (var i = 0; i < seconds * 2; i++) frames.Add(make(frames.Count * 500L, i));
        }

        return frames;
    }

    [Fact]
    public void People_slides_demo_people_are_told_apart()
    {
        var frames = Build(
            (60, (t, _) => Camera(t)),
            (60, (t, i) => Slide(t, i == 0 ? 0.9 : 0)),
            (60, (t, i) => DemoFrame(t, i % 3 == 0)),
            (60, (t, _) => Camera(t)));

        var labels = SegmentClassifier.Classify(frames);

        Assert.Equal(SegmentType.People, labels[60]);
        Assert.Equal(SegmentType.Slides, labels[180]);
        Assert.Equal(SegmentType.Demo, labels[300]);
        Assert.Equal(SegmentType.People, labels[420]);
        Assert.Equal(4, Runs(labels));
    }

    [Fact]
    public void An_idle_pause_inside_a_demo_stays_demo()
    {
        var frames = Build(
            (60, (t, i) => DemoFrame(t, i % 3 == 0)),
            (30, (t, _) => DemoFrame(t, false)),
            (60, (t, i) => DemoFrame(t, i % 3 == 0)));

        Assert.All(SegmentClassifier.Classify(frames), l => Assert.Equal(SegmentType.Demo, l));
    }

    [Fact]
    public void A_switch_from_slides_to_an_idle_demo_snaps_back_to_the_jump()
    {
        var frames = Build(
            (60, (t, _) => Slide(t)),
            (30, (t, i) => i == 0 ? DemoFrame(t, false) with { DiffFrac = 0.8, DiffBox = 1 } : DemoFrame(t, false)),
            (60, (t, i) => DemoFrame(t, i % 2 == 0)));

        var labels = SegmentClassifier.Classify(frames);

        Assert.Equal(SegmentType.Slides, labels[119]);
        Assert.Equal(SegmentType.Demo, labels[120]);
    }

    [Fact]
    public void Viterbi_ignores_a_short_burst_when_switching_is_expensive()
    {
        var evidence = Enumerable.Repeat(-1.0, 20).Concat(Enumerable.Repeat(1.0, 3)).Concat(Enumerable.Repeat(-1.0, 20)).ToArray();
        Assert.All(SegmentClassifier.Viterbi(evidence, _ => 5), Assert.False);
        Assert.Contains(true, SegmentClassifier.Viterbi(evidence, _ => 0.5));
    }

    private static int Runs(SegmentType[] labels) => 1 + labels.Zip(labels.Skip(1)).Count(p => p.First != p.Second);
}

public class SlideDetectorTests
{
    private const int W = FrameReader.Width, H = FrameReader.Height;

    /// <summary>A white slide on the stage with dark "text" bars at the given rows.</summary>
    private static byte[] Picture(params int[] textRows)
    {
        var frame = new byte[W * H];
        for (var y = StageGeometry.StageY0; y < StageGeometry.StageY1; y++)
        {
            for (var x = StageGeometry.StageX0; x < StageGeometry.StageX1; x++) frame[y * W + x] = 240;
        }

        foreach (var row in textRows)
        {
            for (var y = row; y < row + 6; y++)
            {
                for (var x = 40; x < 300; x++) frame[y * W + x] = 30;
            }
        }

        return frame;
    }

    private static IReadOnlyList<SlideState> Run(params (int Seconds, byte[] Frame)[] parts)
    {
        var detector = new SlideDetector();
        long t = 0;
        foreach (var (seconds, frame) in parts)
        {
            for (var i = 0; i < seconds * 2; i++, t += 500) detector.Add(t, frame);
        }

        return detector.Finish(t);
    }

    [Fact]
    public void A_build_adds_a_step_and_a_new_slide_a_number()
    {
        var states = Run((10, Picture(40)), (10, Picture(40, 80)), (10, Picture(150, 200)));

        Assert.Equal([(1, 0), (1, 1), (2, 0)], states.Select(s => (s.Number, s.Step)));
        Assert.Equal([0L, 10_000, 20_000], states.Select(s => s.StartMs));
    }

    [Fact]
    public void Going_back_to_a_slide_is_a_revisit()
    {
        var states = Run((10, Picture(40)), (10, Picture(150, 200)), (10, Picture(40)));

        Assert.Equal([1, 2, 1], states.Select(s => s.Number));
        Assert.True(states[2].Revisit);
    }

    [Fact]
    public void A_short_overlay_that_goes_away_is_ignored()
    {
        var slide = Picture(40);
        var withPopup = Picture(40, 220);
        var states = Run((10, slide), (4, withPopup), (10, slide));

        Assert.Single(states);
        Assert.Equal(24_000, states[0].EndMs);
    }

    [Fact]
    public void A_black_loading_screen_is_not_a_slide()
    {
        var black = new byte[W * H];
        var states = Run((4, black), (10, Picture(40)));

        Assert.Single(states);
        Assert.Equal(4_000, states[0].StartMs);
    }

    [Fact]
    public void Content_box_excludes_the_letterbox()
    {
        var frame = new byte[W * H];
        for (var y = 50; y < 200; y++)
        {
            for (var x = 30; x < 330; x++) frame[y * W + x] = 200;
        }

        Assert.Equal((30, 50, 300, 150), SlideDetector.ContentBox(frame));
    }
}

public class SegmentOutputTests
{
    private static Transcript Transcript() => new("u", "Review", "en", "network",
    [
        new TranscriptEntry("1", "Ann", TimeSpan.FromSeconds(5), TimeSpan.FromSeconds(8), "Hello."),
        new TranscriptEntry("2", "Bob", TimeSpan.FromSeconds(65), null, "Next slide."),
        new TranscriptEntry("3", "Ann", TimeSpan.FromSeconds(70), null, "Right."),
    ]);

    private static SegmentationResult Result() => new("C:/v.mp4", "Review", 120_000, (1920, 1080),
        [
            new VideoSegment(1, SegmentType.People, 0, 60_000, ["Ann"], "Hello."),
            new VideoSegment(2, SegmentType.Slides, 60_000, 120_000, ["Bob", "Ann"], "Next slide. Right."),
        ],
        [new Slide(1, 1, 2, 62_000, 120_000, [90_000], false, (0, 68, 1672, 940), null, ["Bob", "Ann"], "Next slide. Right.")],
        "network");

    [Fact]
    public void Text_between_takes_entries_that_start_in_the_range()
    {
        var (speakers, text) = VideoSegmenter.TextBetween(Transcript(), 60_000, 120_000);
        Assert.Equal(["Bob", "Ann"], speakers);
        Assert.Equal("Next slide. Right.", text);
        Assert.Null(VideoSegmenter.TextBetween(null, 0, 1).Text);
    }

    [Fact]
    public void Vtt_has_one_cue_per_segment_or_slide()
    {
        var vtt = SegmentsFormatter.ToVtt(Result());
        Assert.StartsWith("WEBVTT\n", vtt);
        Assert.Contains("00:00:00.000 --> 00:01:00.000\nPeople\n", vtt);
        Assert.Contains("00:01:00.000 --> 00:01:02.000\nSlides\n", vtt);
        Assert.Contains("00:01:02.000 --> 00:02:00.000\nSlide 1\n", vtt);
    }

    [Fact]
    public void Json_uses_upper_case_types_and_milliseconds()
    {
        var json = SegmentsFormatter.ToJson(Result());
        Assert.Contains("\"type\": \"SLIDES\"", json);
        Assert.Contains("\"startMs\": 62000", json);
        Assert.Contains("\"buildStepsMs\": [", json);
    }

    [Fact]
    public void Markdown_links_images_relative_to_the_output()
    {
        var result = Result() with
        {
            Slides = [Result().Slides[0] with { Image = Path.Combine(Path.GetTempPath(), "out", "slides", "slide 001.png") }],
        };
        var md = SegmentsFormatter.ToMarkdown(result, Path.Combine(Path.GetTempPath(), "out"));
        Assert.Contains("![Slide 1](slides/slide%20001.png)", md);
        Assert.Contains("### Slide 1 · 00:01:02–00:02:00 (1 build)", md);
    }

    [Fact]
    public void Transcript_json_round_trips()
    {
        var original = Transcript();
        var read = TranscriptFormatter.FromJson(TranscriptFormatter.ToJson(original));
        Assert.Equal(original.Entries, read.Entries);
        Assert.Equal("network", read.Strategy);
    }

    [Fact]
    public void A_file_that_is_not_a_transcript_is_a_usage_error()
    {
        var ex = Assert.Throws<SpmException>(() => TranscriptFormatter.FromJson("{\"x\": 1}"));
        Assert.Equal(ExitCode.Usage, ex.Code);
    }
}

public class ClipperTests
{
    [Theory]
    [InlineData("83.5", 83.5)]
    [InlineData("1:23", 83)]
    [InlineData("01:02:03.250", 3723.25)]
    [InlineData("0:00", 0)]
    public void Parses_times(string text, double seconds) =>
        Assert.Equal(TimeSpan.FromSeconds(seconds), Clipper.ParseTime(text));

    [Theory]
    [InlineData("")]
    [InlineData("1:75")]
    [InlineData("a")]
    [InlineData("1.5:00")]
    [InlineData("1:2:3:4")]
    [InlineData("-5")]
    public void Rejects_what_is_not_a_time(string text) => Assert.Null(Clipper.ParseTime(text));

    [Fact]
    public void Re_encodes_by_default_and_copies_on_request()
    {
        var encode = Clipper.Arguments("in.mp4", TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(25), "out.mp4", copy: false);
        Assert.Contains("libx264", encode);
        Assert.Equal("15", encode[encode.ToList().IndexOf("-t") + 1]);
        // The default AAC coder hangs on some meeting audio.
        Assert.Equal("fast", encode[encode.ToList().IndexOf("-aac_coder") + 1]);
        // ffmpeg never picks the streams itself.
        Assert.Equal("0:v:0", encode[encode.ToList().IndexOf("-map") + 1]);
        Assert.Contains("0:a:0?", encode);

        var copy = Clipper.Arguments("in.mp4", TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(25), "out.mp4", copy: true);
        Assert.Equal("copy", copy[copy.ToList().IndexOf("-c") + 1]);
        Assert.Contains("0:a:0?", copy);
        Assert.Equal("out.mp4", copy[^1]);
    }

    [Fact]
    public void A_clip_shorter_than_its_range_is_an_error()
    {
        // The reported failure: 2 s to 2036.5 s asked for, 10 s written.
        var error = Assert.Throws<SpmException>(() =>
            Clipper.CheckLength(TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(2), TimeSpan.FromSeconds(2036.5)));
        Assert.Equal(ExitCode.Error, error.Code);

        // Frame rounding, and the longer clips of --copy, are fine.
        Clipper.CheckLength(TimeSpan.FromSeconds(14.6), TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(25));
        Clipper.CheckLength(TimeSpan.FromSeconds(17), TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(25));
    }

    [Theory]
    [InlineData("  Duration: 00:33:58.42, start: 0.000000, bitrate: 512 kb/s", 2038420)]
    [InlineData("  Duration: 25:00:01.50, start: 0.000000", 90001500)]
    public void Reads_the_duration_ffmpeg_reports(string stderr, long ms) =>
        Assert.Equal(ms, (long)Ffmpeg.ParseDuration(stderr)!.Value.TotalMilliseconds);

    [Fact]
    public void No_duration_when_ffmpeg_does_not_know_it() =>
        Assert.Null(Ffmpeg.ParseDuration("  Duration: N/A, bitrate: N/A"));
}

/// <summary>Runs ffmpeg on small generated files. Passes without checking when ffmpeg is absent.</summary>
public sealed class ClipperFileTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "spm-test-" + Guid.NewGuid().ToString("N"));

    public ClipperFileTests() => Directory.CreateDirectory(_dir);

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch (IOException) { }
    }

    private static string? FindFfmpeg()
    {
        try { return Ffmpeg.Locate(); }
        catch (SpmException) { return null; }
    }

    private static async Task Generate(string ffmpeg, string output, params string[] args)
    {
        var info = new System.Diagnostics.ProcessStartInfo(ffmpeg)
        {
            RedirectStandardError = true,
            RedirectStandardOutput = true,
            UseShellExecute = false,
        };
        foreach (var arg in new[] { "-y", "-nostdin", "-v", "error" }.Concat(args).Append(output)) info.ArgumentList.Add(arg);
        using var process = System.Diagnostics.Process.Start(info)!;
        var stderr = await process.StandardError.ReadToEndAsync();
        await process.WaitForExitAsync();
        Assert.True(process.ExitCode == 0, stderr);
    }

    private static readonly string[] TwelveSeconds =
    [
        "-f", "lavfi", "-i", "testsrc=size=320x180:rate=16:duration=12",
        "-f", "lavfi", "-i", "sine=frequency=440:sample_rate=16000:duration=12",
        "-c:v", "libx264", "-preset", "ultrafast", "-c:a", "aac", "-shortest",
    ];

    [Fact]
    public async Task An_end_past_the_video_is_clamped_and_the_measured_length_reported()
    {
        if (FindFfmpeg() is not { } ffmpeg) return;
        var input = Path.Combine(_dir, "in.mp4");
        await Generate(ffmpeg, input, TwelveSeconds);

        var output = Path.Combine(_dir, "out.mp4");
        var result = await Clipper.ClipAsync(input, TimeSpan.FromSeconds(2), TimeSpan.FromSeconds(2036.5), output, copy: false);

        Assert.InRange(result.To.TotalSeconds, 11.9, 12.1);
        Assert.InRange(result.Written.TotalSeconds, 9.8, 10.2);
        Assert.True(File.Exists(output));
        Assert.Empty(Directory.GetFiles(_dir, "out.spm-*")); // no partial file left
    }

    [Fact]
    public async Task A_start_past_the_video_is_a_usage_error()
    {
        if (FindFfmpeg() is not { } ffmpeg) return;
        var input = Path.Combine(_dir, "in.mp4");
        await Generate(ffmpeg, input, TwelveSeconds);

        var error = await Assert.ThrowsAsync<SpmException>(() =>
            Clipper.ClipAsync(input, TimeSpan.FromSeconds(30), TimeSpan.FromSeconds(40), Path.Combine(_dir, "out.mp4"), copy: false));
        Assert.Equal(ExitCode.Usage, error.Code);
    }

    [Fact]
    public async Task The_first_video_and_audio_streams_are_cut_whatever_else_the_file_holds()
    {
        if (FindFfmpeg() is not { } ffmpeg) return;
        // A 30-second recording first, then a 12-second black, silent extra pair of streams,
        // which ffmpeg's own choice could have picked.
        var recording = Path.Combine(_dir, "recording.mp4");
        await Generate(ffmpeg, recording,
            "-f", "lavfi", "-i", "testsrc=size=320x180:rate=16:duration=30",
            "-f", "lavfi", "-i", "sine=frequency=440:sample_rate=16000:duration=30",
            "-c:v", "libx264", "-preset", "ultrafast", "-c:a", "aac", "-shortest");
        var leadIn = Path.Combine(_dir, "leadin.mp4");
        await Generate(ffmpeg, leadIn,
            "-f", "lavfi", "-i", "color=black:size=1920x1080:rate=16:duration=12",
            "-f", "lavfi", "-i", "anullsrc=sample_rate=48000:channel_layout=stereo",
            "-c:v", "libx264", "-preset", "ultrafast", "-c:a", "aac", "-t", "12");
        var mixed = Path.Combine(_dir, "mixed.mp4");
        await Generate(ffmpeg, mixed, "-i", recording, "-i", leadIn, "-map", "0", "-map", "1", "-c", "copy");

        var result = await Clipper.ClipAsync(mixed, TimeSpan.FromSeconds(2), TimeSpan.FromSeconds(20),
            Path.Combine(_dir, "out.mp4"), copy: false);
        Assert.InRange(result.Written.TotalSeconds, 17.8, 18.2);
    }
}

public class VideoRangeTests
{
    [Fact]
    public void No_range_means_the_whole_recording() =>
        Assert.Null(VideoDownloader.RangeFor(null, null, 600));

    [Fact]
    public void The_end_is_clamped_to_the_recording()
    {
        var range = VideoDownloader.RangeFor(TimeSpan.FromSeconds(150), TimeSpan.FromSeconds(540), 161.4);
        Assert.Equal((150.0, 161.4), range);
    }

    [Fact]
    public void A_start_past_the_end_is_a_usage_error()
    {
        var error = Assert.Throws<SpmException>(() => VideoDownloader.RangeFor(TimeSpan.FromSeconds(300), TimeSpan.FromSeconds(360), 161.4));
        Assert.Equal(ExitCode.Usage, error.Code);
    }

    [Fact]
    public void Buffering_counts_only_from_the_start_on()
    {
        // The player buffered the opening before it was moved to 2400 s.
        (double, double)[] ranges = [(0, 12), (2398, 2430)];
        Assert.Equal(2430, VideoDownloader.BufferedFrom(ranges, 2400));
        Assert.Equal(2400, VideoDownloader.BufferedFrom([(0, 12)], 2400));
        Assert.Equal(12, VideoDownloader.BufferedFrom([(0, 12)], 0));
    }

    [Fact]
    public void Keeps_the_recording_and_drops_the_lead_in()
    {
        // The reported case: a black, silent lead-in in one media source, then the recording.
        CapturedTrack[] tracks =
        [
            new(0, "audio/mp4; codecs=\"mp4a.40.2\"", 0), new(1, "video/mp4; codecs=\"avc1.42c028\"", 0),
            new(2, "audio/mp4; codecs=\"mp4a.40.2\"", 1), new(3, "video/mp4; codecs=\"avc1.640028\"", 1),
        ];
        var counts = new Dictionary<int, int> { [0] = 3, [1] = 3, [2] = 400, [3] = 400 };
        Assert.Equal([2, 3], VideoDownloader.SelectTracks(tracks, counts));
    }

    [Fact]
    public void Keeps_the_last_buffer_of_each_kind_when_one_source_is_reused()
    {
        CapturedTrack[] tracks =
        [
            new(0, "audio/mp4", 0), new(1, "video/mp4", 0),
            new(2, "audio/mp4", 0), new(3, "video/mp4", 0),
        ];
        var counts = new Dictionary<int, int> { [0] = 3, [1] = 3, [2] = 400, [3] = 400 };
        Assert.Equal([2, 3], VideoDownloader.SelectTracks(tracks, counts));
    }

    [Fact]
    public void A_single_set_of_tracks_is_kept_as_is()
    {
        CapturedTrack[] tracks = [new(0, "audio/mp4", 0), new(1, "video/mp4", 0)];
        var counts = new Dictionary<int, int> { [0] = 28, [1] = 28 };
        Assert.Equal([0, 1], VideoDownloader.SelectTracks(tracks, counts));
    }

    [Fact]
    public void A_newer_source_that_captured_nothing_does_not_count()
    {
        CapturedTrack[] tracks = [new(0, "audio/mp4", 0), new(1, "video/mp4", 0), new(2, "video/mp4", 1)];
        var counts = new Dictionary<int, int> { [0] = 28, [1] = 28 };
        Assert.Equal([0, 1], VideoDownloader.SelectTracks(tracks, counts));
    }

    [Fact]
    public void Buffering_counts_only_while_the_recording_plays()
    {
        Assert.True(VideoDownloader.PlaysRecording(2038.4, 2038.42));
        Assert.False(VideoDownloader.PlaysRecording(12.0, 2038.42)); // the lead-in
        Assert.False(VideoDownloader.PlaysRecording(null, 2038.42));
    }

    [Fact]
    public void Capture_stops_just_past_the_range_and_never_past_the_recording()
    {
        Assert.Equal(2701, VideoDownloader.StopAt((2400, 2700), 4062));
        Assert.Equal(160.9, VideoDownloader.StopAt((150, 161.4), 161.4), 3);
        Assert.Equal(160.9, VideoDownloader.StopAt(null, 161.4), 3);
    }
}
