using SharePointMaster.Core;
using SharePointMaster.Core.Extraction;

namespace SharePointMaster.Tests;

public class UnavailableTextTests
{
    [Theory]
    [InlineData("This item might not exist or is no longer available")]
    [InlineData("You don't have access.")]
    [InlineData("You don’t have access")]
    public void Matches_pages_shown_instead_of_the_player(string text) =>
        Assert.Matches(PaneSelectors.UnavailableText, text);

    [Fact]
    public void Does_not_match_the_download_permission_message() =>
        Assert.DoesNotMatch(PaneSelectors.UnavailableText, "You don't have permission to download");
}

public class PaneTimeTests
{
    [Theory]
    [InlineData("Anna Example 0 minutes 23 seconds", "Anna Example", 0, 0, 23)]
    [InlineData("Anna Example 1 hour 2 minutes 3 seconds", "Anna Example", 1, 2, 3)]
    [InlineData("Anna Example 2 hours 1 minute 1 second", "Anna Example", 2, 1, 1)]
    [InlineData("Anna Example 5 minutes", "Anna Example", 0, 5, 0)]
    [InlineData("Anna Example 1 hour", "Anna Example", 1, 0, 0)]
    [InlineData("Anna Example 1 hour 30 seconds", "Anna Example", 1, 0, 30)]
    [InlineData("Anna Example 42 seconds", "Anna Example", 0, 0, 42)]
    [InlineData("Room 12 3 minutes 4 seconds", "Room 12", 0, 3, 4)]
    public void Label_gives_speaker_and_time(string label, string speaker, int h, int m, int s)
    {
        Assert.True(PaneTime.TryParseLabel(label, out var actualSpeaker, out var time));
        Assert.Equal(speaker, actualSpeaker);
        Assert.Equal(new TimeSpan(h, m, s), time);
    }

    [Fact]
    public void Label_without_speaker_gives_time_only()
    {
        Assert.True(PaneTime.TryParseLabel("0 minutes 7 seconds", out var speaker, out var time));
        Assert.Null(speaker);
        Assert.Equal(TimeSpan.FromSeconds(7), time);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("  ")]
    [InlineData("Anna Example")]
    [InlineData("Anna Example 0 Minuten 23 Sekunden")]
    public void Label_that_is_not_understood_is_rejected(string? label)
    {
        Assert.False(PaneTime.TryParseLabel(label, out _, out _));
    }

    [Theory]
    [InlineData("0:23", 0, 0, 23)]
    [InlineData("12:05", 0, 12, 5)]
    [InlineData("1:02:03", 1, 2, 3)]
    public void Clock_is_parsed(string text, int h, int m, int s)
    {
        Assert.True(PaneTime.TryParseClock(text, out var time));
        Assert.Equal(new TimeSpan(h, m, s), time);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("23")]
    [InlineData("a:bc")]
    [InlineData("1:2:3:4")]
    public void Clock_that_is_not_a_time_is_rejected(string? text)
    {
        Assert.False(PaneTime.TryParseClock(text, out _));
    }
}

public class ScrollMergerTests
{
    private static PaneRow Speech(int position, string text, string? label, int setSize = 5,
        string? speaker = null, string? time = null) =>
        new($"t/{position}", position, setSize, true, text, label, speaker, time);

    private static PaneRow Event(int position, int setSize = 5) =>
        new($"t/{position}", position, setSize, false, "Anna Example started transcription", "  ", null, null);

    [Fact]
    public void Overlapping_batches_are_merged_without_duplicates()
    {
        var merger = new ScrollMerger();

        var first = merger.Add([
            Event(1),
            Speech(2, "One.", "Anna Example 0 minutes 5 seconds", speaker: "Anna Example", time: "0:05"),
            Speech(3, "Two.", "Anna Example 0 minutes 9 seconds"),
        ]);
        var second = merger.Add([
            Speech(3, "Two.", "Anna Example 0 minutes 9 seconds"),
            Speech(4, "Three.", "Ben Example 0 minutes 14 seconds", speaker: "Ben Example", time: "0:14"),
            Speech(5, "Four.", "Ben Example 1 minute"),
        ]);

        Assert.Equal(3, first);
        Assert.Equal(2, second);
        Assert.Equal(5, merger.ExpectedRows);
        Assert.True(merger.IsComplete);

        var entries = merger.Build();
        Assert.Equal(["One.", "Two.", "Three.", "Four."], entries.Select(e => e.Text));
        Assert.Equal(["Anna Example", "Anna Example", "Ben Example", "Ben Example"], entries.Select(e => e.Speaker));
        Assert.Equal([5, 9, 14, 60], entries.Select(e => (int)e.Start.TotalSeconds));
        Assert.All(entries, e => Assert.Null(e.End));
        Assert.Equal("t/2", entries[0].Id);
    }

    [Fact]
    public void Entries_come_out_in_list_order_whatever_order_they_were_seen_in()
    {
        var merger = new ScrollMerger();
        merger.Add([Speech(3, "Three.", "A 0 minutes 3 seconds", 3)]);
        merger.Add([Speech(1, "One.", "A 0 minutes 1 seconds", 3), Speech(2, "Two.", "A 0 minutes 2 seconds", 3)]);

        Assert.Equal(["One.", "Two.", "Three."], merger.Build().Select(e => e.Text));
    }

    [Fact]
    public void Missing_rows_leave_the_merger_incomplete()
    {
        var merger = new ScrollMerger();
        merger.Add([Speech(1, "One.", "A 0 minutes 1 seconds", 4), Speech(4, "Four.", "A 0 minutes 4 seconds", 4)]);

        Assert.False(merger.IsComplete);
        Assert.Equal(2, merger.SeenRows);
    }

    [Fact]
    public void Without_a_readable_label_speaker_and_time_come_from_the_group_header()
    {
        var merger = new ScrollMerger();
        merger.Add([
            Speech(1, "Eins.", "Anna Example 0 Minuten 5 Sekunden", 3, speaker: "Anna Example", time: "0:05"),
            Speech(2, "Zwei.", "Anna Example 0 Minuten 9 Sekunden", 3),
            Speech(3, "Drei.", "Ben Example 1 Minute 2 Sekunden", 3, speaker: "Ben Example", time: "1:02"),
        ]);

        var entries = merger.Build();
        Assert.Equal(["Anna Example", "Anna Example", "Ben Example"], entries.Select(e => e.Speaker));
        Assert.Equal([5, 5, 62], entries.Select(e => (int)e.Start.TotalSeconds));
    }

    [Fact]
    public void Text_is_trimmed_and_empty_rows_are_dropped()
    {
        var merger = new ScrollMerger();
        merger.Add([
            Speech(1, "  Hello \n  there.  ", "A 0 minutes 1 seconds", 2),
            Speech(2, "   ", "A 0 minutes 2 seconds", 2),
        ]);

        var entry = Assert.Single(merger.Build());
        Assert.Equal("Hello there.", entry.Text);
    }

    [Fact]
    public void Rows_without_position_are_told_apart_by_id()
    {
        var merger = new ScrollMerger();
        var row = new PaneRow("t/1", null, null, true, "One.", "A 0 minutes 1 seconds", null, null);
        merger.Add([row, row with { Id = "t/2", Text = "Two." }]);
        merger.Add([row]);

        Assert.Null(merger.ExpectedRows);
        Assert.False(merger.IsComplete);
        Assert.Equal(["One.", "Two."], merger.Build().Select(e => e.Text));
    }
}

public class PaneOpenerTests
{
    private static ButtonState Button(string? expanded = null, bool visible = true, bool inPane = false,
        string? pressed = null, string? selected = null) =>
        new("button", "menuitem", "Transcript", "Transcript", expanded, pressed, selected, null, inPane, visible);

    [Fact]
    public void The_button_reports_open_and_closed_by_its_toggle_state()
    {
        // As recorded: aria-expanded "true" with the pane open, "false" once it is closed.
        Assert.True(PaneOpener.SaysOpen(Button(expanded: "true")));
        Assert.False(PaneOpener.SaysOpen(Button(expanded: "false")));
        Assert.False(PaneOpener.SaysOpen(Button()));
        // Other players may use another toggle attribute.
        Assert.True(PaneOpener.SaysOpen(Button(pressed: "true")));
        Assert.True(PaneOpener.SaysOpen(Button(selected: "true")));
    }

    [Fact]
    public void The_chosen_button_is_visible_and_outside_the_pane()
    {
        ButtonState[] candidates = [Button(inPane: true), Button(visible: false), Button()];
        Assert.Equal(2, PaneOpener.Pick(candidates));
        Assert.Equal(-1, PaneOpener.Pick([Button(inPane: true), Button(visible: false)]));
        Assert.Equal(-1, PaneOpener.Pick([]));
    }

    [Fact]
    public void A_transcript_the_listing_reports_but_the_pane_never_shows_is_an_error()
    {
        var error = TranscriptExtractor.NotShown(new TranscriptListing(1, "en-us"), buttonFound: false, clicks: 0);
        Assert.Equal(ExitCode.Error, error.Code);
        Assert.Contains("no Transcript button was found", error.Message);
        Assert.Contains("spm probe", error.Message);

        var clicked = TranscriptExtractor.NotShown(new TranscriptListing(1, "en-us"), buttonFound: true, clicks: 1);
        Assert.Equal(ExitCode.Error, clicked.Code);
        Assert.Contains("was clicked", clicked.Message);
    }

    [Fact]
    public void Without_evidence_of_a_transcript_it_is_still_no_transcript()
    {
        Assert.Equal(ExitCode.NoTranscript, TranscriptExtractor.NotShown(null, buttonFound: false, clicks: 0).Code);
        Assert.Equal(ExitCode.NoTranscript, TranscriptExtractor.NotShown(new TranscriptListing(0, null), true, 1).Code);
    }
}
