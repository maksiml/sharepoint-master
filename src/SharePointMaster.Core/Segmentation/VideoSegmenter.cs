using System.Diagnostics;
using System.Globalization;
using SharePointMaster.Core.Media;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Segmentation;

public sealed record SegmentOptions(
    string? SlidesDir = null,
    Transcript? Transcript = null,
    Action<string>? Log = null);

/// <summary>A stretch of the recording with one kind of content.</summary>
public sealed record VideoSegment(
    int Index,
    SegmentType Type,
    long StartMs,
    long EndMs,
    IReadOnlyList<string> Speakers,
    string? Text);

/// <summary>One distinct slide, as long as it stays on screen (including its builds).</summary>
/// <param name="Steps">Start of each build (animation step) after the slide first appeared.</param>
/// <param name="Image">The saved picture of the slide, fully built, when slide images were requested.</param>
/// <param name="Box">The slide's area in the source video, in pixels (x, y, width, height).</param>
public sealed record Slide(
    int Index,
    int Number,
    int Segment,
    long StartMs,
    long EndMs,
    IReadOnlyList<long> Steps,
    bool Revisit,
    (int X, int Y, int W, int H) Box,
    string? Image,
    IReadOnlyList<string> Speakers,
    string? Text);

public sealed record SegmentationResult(
    string Source,
    string? Title,
    long DurationMs,
    (int Width, int Height)? SourceSize,
    IReadOnlyList<VideoSegment> Segments,
    IReadOnlyList<Slide> Slides,
    string? TranscriptStrategy);

/// <summary>
/// Marks what a meeting recording shows when: people, slides or a demo, and each slide.
/// Works on a local video file; see documentation/Design.md, "Video segmentation".
/// </summary>
public static class VideoSegmenter
{
    public static async Task<SegmentationResult> AnalyzeAsync(string file, SegmentOptions options,
        CancellationToken ct = default)
    {
        var log = options.Log ?? (_ => { });
        var ffmpeg = Ffmpeg.Locate();
        if (!File.Exists(file)) throw new SpmException(ExitCode.Usage, $"The file '{file}' does not exist.");

        // Pass 1: measure every analysis frame.
        var watch = Stopwatch.StartNew();
        var extractor = new FeatureExtractor();
        var frames = new List<FrameFeatures>();
        var info = await FrameReader.ReadAsync(ffmpeg, file, (t, f) => frames.Add(extractor.Next(t, f)), ct: ct);
        if (frames.Count == 0) throw new SpmException(ExitCode.Error, "The video has no frames ffmpeg could read.");
        var size = info.Size;
        var durationMs = Math.Max(frames[^1].TimeMs + 1, info.DurationMs ?? frames[^1].TimeMs + (long)(1000 / FrameReader.Fps));
        log($"segments: measured {frames.Count} frames in {watch.Elapsed.TotalSeconds:F1}s");

        // Classify, and turn runs of one label into segments.
        var labels = SegmentClassifier.Classify(frames);
        var runs = new List<(SegmentType Type, long Start, long End)>();
        for (var i = 0; i < labels.Length; i++)
        {
            var end = i + 1 < frames.Count ? frames[i + 1].TimeMs : durationMs;
            if (runs.Count > 0 && runs[^1].Type == labels[i]) runs[^1] = (labels[i], runs[^1].Start, end);
            else runs.Add((labels[i], i == 0 ? 0 : frames[i].TimeMs, end));
        }

        // Pass 2: find the slides in each slides segment.
        var slideStates = new List<(int Segment, SlideState State)>();
        for (var s = 0; s < runs.Count; s++)
        {
            if (runs[s].Type != SegmentType.Slides) continue;
            var detector = new SlideDetector();
            await FrameReader.ReadAsync(ffmpeg, file, detector.Add, runs[s].Start, runs[s].End, ct);
            foreach (var state in detector.Finish(runs[s].End)) slideStates.Add((s, state));
        }

        log($"segments: {runs.Count} segments, {slideStates.Count} slide states in {watch.Elapsed.TotalSeconds:F1}s");

        var slides = GroupSlides(slideStates, size);
        if (options.SlidesDir is { } dir)
        {
            slides = await SaveImagesAsync(ffmpeg, file, slides, slideStates, dir, size, log, ct);
        }

        var transcript = options.Transcript;
        var segments = runs.Select((r, i) =>
        {
            var (speakers, text) = TextBetween(transcript, r.Start, r.End);
            return new VideoSegment(i + 1, r.Type, r.Start, r.End, speakers, text);
        }).ToList();
        slides = slides.Select(sl =>
        {
            var (speakers, text) = TextBetween(transcript, sl.StartMs, sl.EndMs);
            return sl with { Speakers = speakers, Text = text };
        }).ToList();

        return new SegmentationResult(Path.GetFullPath(file), transcript?.Title, durationMs, size, segments, slides,
            transcript?.Strategy);
    }

    /// <summary>
    /// Joins consecutive states of one slide (its builds) into one slide, and numbers slides
    /// across the whole recording: a slide shown again in a later share keeps its number.
    /// </summary>
    internal static List<Slide> GroupSlides(List<(int Segment, SlideState State)> states, (int Width, int Height)? size)
    {
        var slides = new List<Slide>();
        var known = new List<(int Number, byte[] Picture)>();
        var localToGlobal = new Dictionary<(int Segment, int Local), int>();
        for (var i = 0; i < states.Count; i++)
        {
            var (segment, state) = states[i];
            var continues = slides.Count > 0 && i > 0
                && states[i - 1].Segment == segment
                && states[i - 1].State.Number == state.Number
                && state.Step > states[i - 1].State.Step
                && !state.Revisit;
            if (continues)
            {
                var last = slides[^1];
                slides[^1] = last with { EndMs = state.EndMs, Steps = [.. last.Steps, state.StartMs] };
                known.Add((last.Number, state.Picture));
                continue;
            }

            int number;
            bool revisit;
            if (localToGlobal.TryGetValue((segment, state.Number), out var mapped))
            {
                (number, revisit) = (mapped, true);
            }
            else
            {
                var match = known.FindIndex(k => SlideState.SamePicture(k.Picture, state.Picture));
                (number, revisit) = match >= 0
                    ? (known[match].Number, true)
                    : (known.Select(k => k.Number).DefaultIfEmpty(0).Max() + 1, false);
                localToGlobal[(segment, state.Number)] = number;
            }

            known.Add((number, state.Picture));
            slides.Add(new Slide(slides.Count + 1, number, segment + 1, state.StartMs, state.EndMs, [],
                revisit, ToSource(state.Box, size), null, [], null));
        }

        return slides;
    }

    private static (int X, int Y, int W, int H) ToSource((int X, int Y, int W, int H) box, (int Width, int Height)? size)
    {
        var (w, h) = size ?? (FrameReader.Width, FrameReader.Height);
        double sx = (double)w / FrameReader.Width, sy = (double)h / FrameReader.Height;
        var x = (int)Math.Floor(box.X * sx);
        var y = (int)Math.Floor(box.Y * sy);
        var right = Math.Min(w, (int)Math.Ceiling((box.X + box.W) * sx));
        var bottom = Math.Min(h, (int)Math.Ceiling((box.Y + box.H) * sy));
        // Even sizes keep every image encoder happy.
        return (x, y, (right - x) & ~1, (bottom - y) & ~1);
    }

    private static async Task<List<Slide>> SaveImagesAsync(string ffmpeg, string file, List<Slide> slides,
        List<(int Segment, SlideState State)> states, string dir, (int Width, int Height)? size,
        Action<string> log, CancellationToken ct)
    {
        Directory.CreateDirectory(dir);
        var result = new List<Slide>();
        foreach (var slide in slides)
        {
            // The last state of the slide shows it fully built; take a frame from its middle.
            var last = states.Last(s => s.Segment + 1 == slide.Segment && s.State.EndMs == slide.EndMs).State;
            var at = last.StartMs + (last.EndMs - last.StartMs) / 2;
            var box = ToSource(last.Box, size);
            var path = Path.Combine(dir, $"slide-{slide.Index:000}.png");
            await ExtractFrameAsync(ffmpeg, file, at, box, path, ct);
            result.Add(slide with { Image = Path.GetFullPath(path), Box = box });
        }

        log($"segments: saved {result.Count} slide images to {Path.GetFullPath(dir)}");
        return result;
    }

    private static async Task ExtractFrameAsync(string ffmpeg, string file, long atMs, (int X, int Y, int W, int H) box,
        string outPath, CancellationToken ct)
    {
        var info = new ProcessStartInfo(ffmpeg)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in new[]
                 {
                     "-y", "-nostdin", "-v", "error", "-ss", (atMs / 1000.0).ToString("0.###", CultureInfo.InvariantCulture),
                     "-i", file, "-map", "0:v:0", "-frames:v", "1", "-vf", $"crop={box.W}:{box.H}:{box.X}:{box.Y}", outPath,
                 })
        {
            info.ArgumentList.Add(arg);
        }

        using var process = Process.Start(info) ?? throw new SpmException(ExitCode.Error, "Could not start ffmpeg.");
        var stderr = await process.StandardError.ReadToEndAsync(ct);
        await process.WaitForExitAsync(ct);
        if (process.ExitCode != 0)
        {
            throw new SpmException(ExitCode.Error, "ffmpeg could not save a slide image: " + stderr.Trim());
        }
    }

    /// <summary>The speakers and text of the transcript entries that start in [start, end).</summary>
    internal static (IReadOnlyList<string> Speakers, string? Text) TextBetween(Transcript? transcript, long startMs, long endMs)
    {
        if (transcript is null) return ([], null);
        var entries = transcript.Entries
            .Where(e => e.Start.TotalMilliseconds >= startMs && e.Start.TotalMilliseconds < endMs)
            .ToList();
        var speakers = entries.Select(e => e.Speaker).OfType<string>().Distinct().ToList();
        return (speakers, entries.Count == 0 ? null : string.Join(" ", entries.Select(e => e.Text.Trim())));
    }
}
