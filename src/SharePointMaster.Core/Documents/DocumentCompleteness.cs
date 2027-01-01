namespace SharePointMaster.Core.Documents;

/// <summary>
/// Whether a capture holds the whole document: the words read from the pages and notes against the
/// count in Word's status bar, and the pages that still look laid out but not filled in.
/// <see cref="HeadersOrFooters"/>: the pages had header or footer text, which the Markdown leaves out.
/// </summary>
public sealed record DocumentCompleteness(int? ExpectedWords, int CapturedWords, IReadOnlyList<int> IncompletePages, bool HeadersOrFooters = false)
{
    /// <summary>
    /// Below this share of Word's count the capture is incomplete. Complete captures of the mock
    /// documents read 94 to 100% (Word counts some text the page does not show as words, such as
    /// text boxes, and splits words slightly differently).
    /// </summary>
    public const double MinimumShare = 0.9;

    public double? Share => ExpectedWords is > 0 ? (double)CapturedWords / ExpectedWords.Value : null;

    public bool Complete => IncompletePages.Count == 0 && (Share is null || Share >= MinimumShare);

    public static DocumentCompleteness Check(DocumentCapture capture)
    {
        var words = 0;
        var incomplete = new List<int>();
        var furniture = false;
        for (var i = 0; i < capture.Pages.Count; i++)
        {
            var fill = WordHtmlParser.Fill(capture.Pages[i]);
            words += fill.Words;
            furniture |= fill.FurnitureCharacters > 0;
            if (fill.Shells > 0) incomplete.Add(i + 1);
        }

        foreach (var note in capture.Footnotes.Concat(capture.Endnotes))
        {
            words += WordHtmlParser.Fill("<div class=\"PageContent\">" + note.Html + "</div>").Words;
        }

        // A page Word counted but that was never captured.
        if (capture.PageCount is { } count)
        {
            for (var n = capture.Pages.Count + 1; n <= count; n++) incomplete.Add(n);
        }

        return new DocumentCompleteness(capture.WordCount, words, incomplete, furniture);
    }

    /// <summary>A sentence for a person, when the capture is incomplete.</summary>
    public string? Warning()
    {
        if (Complete) return null;
        var parts = new List<string>();
        if (Share is { } share && share < MinimumShare)
        {
            parts.Add($"only {CapturedWords} of the {ExpectedWords} words Word counts were read ({share:P0})");
        }

        if (IncompletePages.Count > 0)
        {
            parts.Add($"{IncompletePages.Count} pages were not filled in ({string.Join(", ", IncompletePages.Take(10))}{(IncompletePages.Count > 10 ? ", ..." : "")})");
        }

        return "The document was not read completely: " + string.Join("; ", parts)
               + ". Word for the web may be slow to show this document; try again, or with a longer --timeout.";
    }
}
