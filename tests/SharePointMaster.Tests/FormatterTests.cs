using System.Text.Json;
using SharePointMaster.Core.Formatting;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Tests;

public class FormatterTests
{
    private static TimeSpan At(int minutes, int seconds, int ms = 0) => new(0, 0, minutes, seconds, ms);

    private static Transcript Sample(bool withEnds) => new(
        "https://contoso.sharepoint.com/rec",
        "Weekly sync",
        "en-US",
        withEnds ? "network" : "dom",
        [
            new("t/1", "Anna Example", At(0, 5, 250), withEnds ? At(0, 8) : null, "We moved the release."),
            new("t/2", "Anna Example", At(0, 9), withEnds ? At(0, 12) : null, "Billing has an open defect."),
            new("t/3", "Ben Example", At(0, 14), withEnds ? At(0, 15) : null, "Is 3 < 4 & why?"),
            new("t/4", null, At(0, 14), null, "Someone else."),
        ]);

    [Fact]
    public void Json_has_the_documented_fields()
    {
        using var json = JsonDocument.Parse(TranscriptFormatter.ToJson(Sample(withEnds: true)));
        var root = json.RootElement;

        Assert.Equal("https://contoso.sharepoint.com/rec", root.GetProperty("sourceUrl").GetString());
        Assert.Equal("Weekly sync", root.GetProperty("title").GetString());
        Assert.Equal("en-US", root.GetProperty("language").GetString());
        Assert.Equal("network", root.GetProperty("strategy").GetString());
        Assert.Equal(4, root.GetProperty("entryCount").GetInt32());

        var first = root.GetProperty("entries")[0];
        Assert.Equal("t/1", first.GetProperty("id").GetString());
        Assert.Equal("Anna Example", first.GetProperty("speaker").GetString());
        Assert.Equal("00:00:05.250", first.GetProperty("start").GetString());
        Assert.Equal("00:00:08.000", first.GetProperty("end").GetString());
        Assert.Equal("We moved the release.", first.GetProperty("text").GetString());

        var last = root.GetProperty("entries")[3];
        Assert.Equal(JsonValueKind.Null, last.GetProperty("speaker").ValueKind);
        Assert.Equal(JsonValueKind.Null, last.GetProperty("end").ValueKind);
    }

    [Fact]
    public void Json_keeps_text_readable()
    {
        Assert.Contains("Is 3 < 4 & why?", TranscriptFormatter.ToJson(Sample(withEnds: true)));
    }

    [Fact]
    public void Vtt_uses_the_end_times_of_the_source()
    {
        var vtt = TranscriptFormatter.ToVtt(Sample(withEnds: true));

        Assert.StartsWith("WEBVTT\n\n00:00:05.250 --> 00:00:08.000\n<v Anna Example>We moved the release.\n", vtt);
        Assert.Contains("<v Ben Example>Is 3 &lt; 4 &amp; why?\n", vtt);
    }

    [Fact]
    public void Vtt_fills_missing_end_times_from_the_next_entry()
    {
        var vtt = TranscriptFormatter.ToVtt(Sample(withEnds: false));

        Assert.Contains("00:00:05.250 --> 00:00:09.000\n", vtt);
        Assert.Contains("00:00:09.000 --> 00:00:14.000\n", vtt);
        // The next entry starts at the same time: the cue still gets a length.
        Assert.Contains("00:00:14.000 --> 00:00:15.000\n<v Ben Example>", vtt);
        // Last entry, no speaker.
        Assert.EndsWith("00:00:14.000 --> 00:00:19.000\nSomeone else.\n", vtt);
    }

    [Fact]
    public void Markdown_merges_consecutive_entries_of_one_speaker()
    {
        var markdown = TranscriptFormatter.ToMarkdown(Sample(withEnds: false));

        Assert.Equal(
            "# Weekly sync\n" +
            "\n" +
            "**Anna Example** [00:00:05]\n" +
            "We moved the release. Billing has an open defect.\n" +
            "\n" +
            "**Ben Example** [00:00:14]\n" +
            "Is 3 < 4 & why?\n" +
            "\n" +
            "**Unknown speaker** [00:00:14]\n" +
            "Someone else.\n",
            markdown);
    }

    [Fact]
    public void Markdown_starts_a_new_paragraph_when_one_speaker_goes_on_for_long()
    {
        var transcript = new Transcript("https://x", null, null, "dom",
        [
            new(null, "Anna Example", At(0, 0), null, "One."),
            new(null, "Anna Example", At(0, 59), null, "Two."),
            new(null, "Anna Example", At(1, 0), null, "Three."),
            new(null, "Anna Example", At(1, 30), null, "Four."),
        ]);

        Assert.Equal(
            "**Anna Example** [00:00:00]\n" +
            "One. Two.\n" +
            "\n" +
            "**Anna Example** [00:01:00]\n" +
            "Three. Four.\n",
            TranscriptFormatter.ToMarkdown(transcript));
    }

    [Fact]
    public void Times_past_a_day_keep_counting_hours()
    {
        Assert.Equal("25:01:02.003", TranscriptFormatter.Time(new TimeSpan(1, 1, 1, 2, 3)));
    }
}
