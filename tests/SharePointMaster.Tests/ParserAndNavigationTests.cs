using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Extraction;

namespace SharePointMaster.Tests;

public class StreamTranscriptParserTests
{
    // Synthetic, in the shape of http://stream.office.com/schemas/transcript.json.
    private const string Document = """
        {
          "$schema": "http://stream.office.com/schemas/transcript.json",
          "version": "1.0.0",
          "type": "Transcript",
          "entries": [
            {
              "id": "abc/7",
              "text": "Second sentence.",
              "speakerDisplayName": "Ben Example",
              "startOffset": "00:00:33.1999816",
              "endOffset": "00:00:37.9999816"
            },
            {
              "id": "abc/5",
              "text": "  First sentence. ",
              "speakerDisplayName": "Anna Example",
              "startOffset": "00:00:23.4399816",
              "endOffset": "00:00:30.7999816"
            },
            { "id": "abc/8", "text": "", "startOffset": "00:00:40", "endOffset": "00:00:41" },
            { "id": "abc/9", "text": "No speaker, no end.", "speakerDisplayName": null, "startOffset": "01:00:00" }
          ]
        }
        """;

    [Fact]
    public void Entries_are_read_in_time_order()
    {
        var entries = StreamTranscriptParser.TryParse(Document);

        Assert.NotNull(entries);
        Assert.Equal(["abc/5", "abc/7", "abc/9"], entries.Select(e => e.Id));
        Assert.Equal("First sentence.", entries[0].Text);
        Assert.Equal("Anna Example", entries[0].Speaker);
        Assert.Equal(23.44, entries[0].Start.TotalSeconds, 2);
        Assert.Equal(30.8, entries[0].End!.Value.TotalSeconds, 2);
        Assert.Null(entries[2].Speaker);
        Assert.Null(entries[2].End);
        Assert.Equal(TimeSpan.FromHours(1), entries[2].Start);
    }

    [Theory]
    [InlineData("WEBVTT\n\n00:00.000 --> 00:01.000\nHello")]
    [InlineData("[1, 2, 3]")]
    [InlineData("""{ "media": { "transcripts": [] } }""")]
    [InlineData("""{ "entries": "none" }""")]
    public void Other_content_is_not_a_transcript(string body)
    {
        Assert.Null(StreamTranscriptParser.TryParse(body));
    }

    [Fact]
    public void Listing_gives_count_and_language_of_the_default_transcript()
    {
        var listing = StreamTranscriptParser.TryParseListing("""
            { "media": { "transcripts": [
              { "id": "1", "languageTag": "de-DE", "isDefault": false },
              { "id": "2", "languageTag": "en-US", "isDefault": true }
            ] } }
            """);

        Assert.Equal(new TranscriptListing(2, "en-US"), listing);
    }

    [Fact]
    public void Listing_of_a_recording_without_transcript_is_empty()
    {
        Assert.Equal(new TranscriptListing(0, null),
            StreamTranscriptParser.TryParseListing("""{ "media": { "transcripts": [] } }"""));
    }

    [Fact]
    public void A_transcript_document_is_not_a_listing()
    {
        Assert.Null(StreamTranscriptParser.TryParseListing(Document));
    }
}

public class NetworkCaptureTests
{
    [Theory]
    [InlineData("https://contoso-my.sharepoint.com/personal/a/_api/v2.1/drives/b!x/items/01ABC/media/transcripts/guid/streamContent?format=json", true)]
    [InlineData("https://contoso-my.sharepoint.com/personal/a/_api/v2.1/drives/b!x/items/01ABC?select=media%2Ftranscripts&%24expand=media%2Ftranscripts", true)]
    [InlineData("https://contoso-my.sharepoint.com/personal/a/_api/v2.1/drives/b!x/items/01ABC", false)]
    [InlineData("https://config.example.com/transcripts", false)]
    public void Only_transcript_requests_for_a_drive_item_are_read(string url, bool expected)
    {
        Assert.Equal(expected, NetworkCapture.IsCandidate(url));
    }
}

public class NavigationTests
{
    [Theory]
    [InlineData("https://contoso-my.sharepoint.com/personal/a/_layouts/15/stream.aspx?id=x", PageKind.Content)]
    [InlineData("https://login.microsoftonline.com/tenant/oauth2/authorize?x=1", PageKind.SignIn)]
    [InlineData("https://login.live.com/login.srf", PageKind.SignIn)]
    [InlineData("https://login.contoso.com/adfs/ls", PageKind.SignIn)]
    [InlineData("https://contoso.sharepoint.com/_layouts/15/AccessDenied.aspx?Source=x", PageKind.AccessDenied)]
    [InlineData("about:blank", PageKind.Blank)]
    [InlineData("", PageKind.Blank)]
    [InlineData(null, PageKind.Blank)]
    public void Pages_are_classified_by_address(string? url, PageKind expected)
    {
        Assert.Equal(expected, Navigation.Classify(url));
    }

    [Theory]
    [InlineData("stream.aspx")]
    [InlineData("file:///c:/x.html")]
    [InlineData("")]
    public void Arguments_that_are_not_web_addresses_are_usage_errors(string url)
    {
        var ex = Assert.Throws<SharePointMaster.Core.SpmException>(() => Navigation.ValidateUrl(url));
        Assert.Equal(SharePointMaster.Core.ExitCode.Usage, ex.Code);
    }
}
