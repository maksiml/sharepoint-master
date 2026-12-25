using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Formatting;

public enum TranscriptFormat
{
    Json,
    Vtt,
    Md,
}

/// <summary>Writes a transcript as JSON, WebVTT or Markdown.</summary>
public static class TranscriptFormatter
{
    /// <summary>A Markdown paragraph of one speaker is split when it has run this long.</summary>
    public static readonly TimeSpan ParagraphSpan = TimeSpan.FromSeconds(60);

    /// <summary>End of the last cue in WebVTT when the source has no end times.</summary>
    private static readonly TimeSpan LastCueLength = TimeSpan.FromSeconds(5);

    public static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web)
    {
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    public static string Format(Transcript transcript, TranscriptFormat format) => format switch
    {
        TranscriptFormat.Json => ToJson(transcript),
        TranscriptFormat.Vtt => ToVtt(transcript),
        _ => ToMarkdown(transcript),
    };

    public static string ToJson(Transcript transcript) => JsonSerializer.Serialize(new
    {
        transcript.SourceUrl,
        transcript.Title,
        transcript.Language,
        transcript.Strategy,
        EntryCount = transcript.Entries.Count,
        Entries = transcript.Entries.Select(e => new
        {
            e.Id,
            e.Speaker,
            Start = Time(e.Start),
            End = e.End is { } end ? Time(end) : null,
            e.Text,
        }),
    }, JsonOptions) + "\n";

    /// <summary>Reads a transcript written by <see cref="ToJson"/>. Throws <see cref="ExitCode.Usage"/> if it is not one.</summary>
    public static Transcript FromJson(string json)
    {
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            string? Text(JsonElement e, string name) =>
                e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : null;

            var entries = root.GetProperty("entries").EnumerateArray().Select(e => new TranscriptEntry(
                Text(e, "id"),
                Text(e, "speaker"),
                ParseTime(Text(e, "start") ?? throw new FormatException("An entry has no start.")),
                Text(e, "end") is { } end ? ParseTime(end) : null,
                Text(e, "text") ?? "")).ToList();

            return new Transcript(Text(root, "sourceUrl") ?? "", Text(root, "title"), Text(root, "language"),
                Text(root, "strategy") ?? "file", entries);
        }
        catch (Exception ex) when (ex is JsonException or KeyNotFoundException or FormatException or InvalidOperationException)
        {
            throw new SpmException(ExitCode.Usage, "The transcript file is not a transcript written by 'spm transcript --format json'.", ex);
        }
    }

    /// <summary>Parses <c>hh:mm:ss.fff</c>, where hours may exceed 23.</summary>
    public static TimeSpan ParseTime(string text)
    {
        var parts = text.Split(':');
        if (parts.Length != 3) throw new FormatException($"'{text}' is not a time.");
        return TimeSpan.FromHours(int.Parse(parts[0], System.Globalization.CultureInfo.InvariantCulture))
               + TimeSpan.FromMinutes(int.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture))
               + TimeSpan.FromSeconds(double.Parse(parts[2], System.Globalization.CultureInfo.InvariantCulture));
    }

    public static string ToVtt(Transcript transcript)
    {
        var text = new StringBuilder("WEBVTT\n");
        var entries = transcript.Entries;
        for (var i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            var end = entry.End ?? (i + 1 < entries.Count ? entries[i + 1].Start : entry.Start + LastCueLength);
            if (end <= entry.Start) end = entry.Start + TimeSpan.FromSeconds(1);

            text.Append('\n').Append(Time(entry.Start)).Append(" --> ").Append(Time(end)).Append('\n');
            if (entry.Speaker is not null) text.Append("<v ").Append(Escape(entry.Speaker)).Append('>');
            text.Append(Escape(entry.Text)).Append('\n');
        }

        return text.ToString();
    }

    public static string ToMarkdown(Transcript transcript)
    {
        var text = new StringBuilder();
        if (transcript.Title is not null) text.Append("# ").Append(transcript.Title).Append('\n');

        string? speaker = null;
        var paragraphStart = TimeSpan.Zero;
        var open = false;

        foreach (var entry in transcript.Entries)
        {
            var startsParagraph = !open
                || entry.Speaker != speaker
                || entry.Start - paragraphStart >= ParagraphSpan;

            if (startsParagraph)
            {
                if (open) text.Append('\n');
                if (text.Length > 0) text.Append('\n');
                text.Append("**").Append(entry.Speaker ?? "Unknown speaker").Append("** [")
                    .Append(Time(entry.Start)[..8]).Append("]\n");
                speaker = entry.Speaker;
                paragraphStart = entry.Start;
                open = true;
            }
            else
            {
                text.Append(' ');
            }

            text.Append(entry.Text);
        }

        if (open) text.Append('\n');
        return text.ToString();
    }

    /// <summary>Formats a time as <c>hh:mm:ss.fff</c>; hours run past 23 for very long recordings.</summary>
    public static string Time(TimeSpan time) =>
        $"{(int)time.TotalHours:00}:{time.Minutes:00}:{time.Seconds:00}.{time.Milliseconds:000}";

    private static string Escape(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
}
