using System.Text;
using System.Text.Json;
using SharePointMaster.Core.Segmentation;

namespace SharePointMaster.Core.Formatting;

public enum SegmentsFormat
{
    Json,
    Vtt,
    Md,
}

/// <summary>Writes a segmentation result as JSON, WebVTT chapters or Markdown.</summary>
public static class SegmentsFormatter
{
    /// <param name="baseDir">Where the output will be written: Markdown links images relative to it.</param>
    public static string Format(SegmentationResult result, SegmentsFormat format, string? baseDir = null) => format switch
    {
        SegmentsFormat.Json => ToJson(result),
        SegmentsFormat.Vtt => ToVtt(result),
        _ => ToMarkdown(result, baseDir),
    };

    public static string Label(SegmentType type) => type.ToString().ToUpperInvariant();

    public static string ToJson(SegmentationResult result) => JsonSerializer.Serialize(new
    {
        result.Source,
        result.Title,
        result.DurationMs,
        Duration = Time(result.DurationMs),
        SourceWidth = result.SourceSize?.Width,
        SourceHeight = result.SourceSize?.Height,
        result.TranscriptStrategy,
        SegmentCount = result.Segments.Count,
        SlideCount = result.Slides.Count,
        Segments = result.Segments.Select(s => new
        {
            s.Index,
            Type = Label(s.Type),
            s.StartMs,
            s.EndMs,
            Start = Time(s.StartMs),
            End = Time(s.EndMs),
            Slides = result.Slides.Where(sl => sl.Segment == s.Index).Select(sl => sl.Index),
            s.Speakers,
            s.Text,
        }),
        Slides = result.Slides.Select(sl => new
        {
            sl.Index,
            sl.Number,
            sl.Segment,
            sl.StartMs,
            sl.EndMs,
            Start = Time(sl.StartMs),
            End = Time(sl.EndMs),
            BuildStepsMs = sl.Steps,
            sl.Revisit,
            Box = new { x = sl.Box.X, y = sl.Box.Y, width = sl.Box.W, height = sl.Box.H },
            sl.Image,
            sl.Speakers,
            sl.Text,
        }),
    }, TranscriptFormatter.JsonOptions) + "\n";

    /// <summary>One cue per segment, and one per slide inside slides segments: usable as chapters.</summary>
    public static string ToVtt(SegmentationResult result)
    {
        var text = new StringBuilder("WEBVTT\n");
        foreach (var segment in result.Segments)
        {
            var slides = result.Slides.Where(s => s.Segment == segment.Index).ToList();
            if (slides.Count == 0)
            {
                Cue(text, segment.StartMs, segment.EndMs, Describe(segment.Type));
                continue;
            }

            if (slides[0].StartMs > segment.StartMs) Cue(text, segment.StartMs, slides[0].StartMs, Describe(segment.Type));
            foreach (var slide in slides) Cue(text, slide.StartMs, slide.EndMs, $"Slide {slide.Number}");
        }

        return text.ToString();
    }

    public static string ToMarkdown(SegmentationResult result, string? baseDir = null)
    {
        var text = new StringBuilder();
        text.Append("# ").Append(result.Title ?? Path.GetFileNameWithoutExtension(result.Source)).Append('\n');
        text.Append('\n').Append($"{result.Segments.Count} segments, {result.Slides.Count} slides, {Time(result.DurationMs)[..8]} long.").Append('\n');

        foreach (var segment in result.Segments)
        {
            text.Append('\n').Append($"## {Time(segment.StartMs)[..8]}–{Time(segment.EndMs)[..8]} {Describe(segment.Type)}");
            if (segment.Speakers.Count > 0) text.Append($" ({string.Join(", ", segment.Speakers)})");
            text.Append('\n');

            var slides = result.Slides.Where(s => s.Segment == segment.Index).ToList();
            if (slides.Count == 0)
            {
                if (segment.Text is not null) text.Append('\n').Append(segment.Text).Append('\n');
                continue;
            }

            foreach (var slide in slides)
            {
                text.Append('\n').Append($"### Slide {slide.Number} · {Time(slide.StartMs)[..8]}–{Time(slide.EndMs)[..8]}");
                if (slide.Revisit) text.Append(" (shown again)");
                if (slide.Steps.Count > 0) text.Append($" ({slide.Steps.Count} build{(slide.Steps.Count == 1 ? "" : "s")})");
                text.Append('\n');
                if (slide.Image is not null) text.Append('\n').Append($"![Slide {slide.Number}]({ImageLink(slide.Image, baseDir)})").Append('\n');
                if (slide.Text is not null) text.Append('\n').Append(slide.Text).Append('\n');
            }
        }

        return text.ToString();
    }

    private static string ImageLink(string image, string? baseDir) => baseDir is null
        ? new Uri(image).AbsoluteUri
        : Uri.EscapeDataString(Path.GetRelativePath(baseDir, image).Replace('\\', '/')).Replace("%2F", "/");

    private static string Describe(SegmentType type) => type switch
    {
        SegmentType.People => "People",
        SegmentType.Slides => "Slides",
        _ => "Demo",
    };

    private static void Cue(StringBuilder text, long start, long end, string label) =>
        text.Append('\n').Append(Time(start)).Append(" --> ").Append(Time(end)).Append('\n').Append(label).Append('\n');

    public static string Time(long ms) => TranscriptFormatter.Time(TimeSpan.FromMilliseconds(ms));
}
