using System.Globalization;
using System.Text.Json;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Extraction;

/// <summary>
/// Reads the transcript document the Stream player loads
/// (schema <c>http://stream.office.com/schemas/transcript.json</c>).
/// </summary>
public static class StreamTranscriptParser
{
    /// <summary>Returns the entries, or null if the text is not a transcript document.</summary>
    public static IReadOnlyList<TranscriptEntry>? TryParse(string json)
    {
        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(json);
        }
        catch (JsonException)
        {
            return null;
        }

        using (document)
        {
            if (document.RootElement.ValueKind != JsonValueKind.Object
                || !document.RootElement.TryGetProperty("entries", out var entries)
                || entries.ValueKind != JsonValueKind.Array)
            {
                return null;
            }

            var result = new List<TranscriptEntry>();
            foreach (var entry in entries.EnumerateArray())
            {
                if (entry.ValueKind != JsonValueKind.Object) continue;

                var text = Text(entry, "text")?.Trim();
                if (string.IsNullOrEmpty(text)) continue;
                if (!TryOffset(entry, "startOffset", out var start)) continue;

                TimeSpan? end = TryOffset(entry, "endOffset", out var endValue) ? endValue : null;
                var speaker = Text(entry, "speakerDisplayName")?.Trim();
                result.Add(new TranscriptEntry(
                    Text(entry, "id"),
                    string.IsNullOrEmpty(speaker) ? null : speaker,
                    start,
                    end,
                    text));
            }

            return result.OrderBy(e => e.Start).ToList();
        }
    }

    /// <summary>
    /// Reads the list of transcripts of a recording from the item metadata the player requests.
    /// Returns null if the text is not that metadata.
    /// </summary>
    public static TranscriptListing? TryParseListing(string json)
    {
        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(json);
        }
        catch (JsonException)
        {
            return null;
        }

        using (document)
        {
            if (document.RootElement.ValueKind != JsonValueKind.Object
                || !document.RootElement.TryGetProperty("media", out var media)
                || media.ValueKind != JsonValueKind.Object
                || !media.TryGetProperty("transcripts", out var transcripts)
                || transcripts.ValueKind != JsonValueKind.Array)
            {
                return null;
            }

            string? language = null;
            var count = 0;
            foreach (var transcript in transcripts.EnumerateArray())
            {
                if (transcript.ValueKind != JsonValueKind.Object) continue;
                count++;
                var isDefault = transcript.TryGetProperty("isDefault", out var flag) && flag.ValueKind == JsonValueKind.True;
                if (language is null || isDefault) language = Text(transcript, "languageTag") ?? language;
            }

            return new TranscriptListing(count, language);
        }
    }

    private static string? Text(JsonElement element, string name) =>
        element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    private static bool TryOffset(JsonElement element, string name, out TimeSpan offset)
    {
        offset = default;
        return Text(element, name) is { } text
            && TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out offset);
    }
}

/// <summary>How many transcripts a recording has, and the language of the default one.</summary>
public sealed record TranscriptListing(int Count, string? Language);
