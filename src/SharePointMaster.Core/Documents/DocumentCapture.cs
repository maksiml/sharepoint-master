namespace SharePointMaster.Core.Documents;

/// <summary>
/// What Word for the web showed of a document: the HTML of each page, the notes and the comment
/// threads. Everything else is worked out from this, so a capture saved to a file can be converted
/// again without a browser. A capture holds the document's content.
/// </summary>
public sealed record DocumentCapture
{
    public required string Url { get; init; }

    public string? Title { get; init; }

    /// <summary>"Viewing" or "Editing", as Word's mode menu shows it.</summary>
    public string? Mode { get; init; }

    /// <summary>The page count and word count from Word's status bar.</summary>
    public int? PageCount { get; init; }

    public int? WordCount { get; init; }

    /// <summary>The HTML of each page (a <c>.Page</c> element), in order.</summary>
    public IReadOnlyList<string> Pages { get; init; } = [];

    /// <summary>The HTML of each footnote, in order, as the note panel showed it.</summary>
    public IReadOnlyList<CapturedNote> Footnotes { get; init; } = [];

    public IReadOnlyList<CapturedNote> Endnotes { get; init; } = [];

    /// <summary>Comment threads in the order of the comments pane, which is the document's order.</summary>
    public IReadOnlyList<CapturedThread> Comments { get; init; } = [];

    /// <summary>Whether comments were read (false when they were not asked for).</summary>
    public bool CommentsRead { get; init; }

    /// <summary>Pictures that had to be rendered as shown (cropped or turned), by position in the document.</summary>
    public IReadOnlyList<RenderedImage> Rendered { get; init; } = [];
}

public sealed record CapturedNote(string Mark, string Html);

public sealed record CapturedThread(bool Resolved, IReadOnlyList<CapturedPost> Posts);

/// <summary>One comment or reply: the author, the time as shown, and the comment's HTML.</summary>
public sealed record CapturedPost(string Author, string When, string Html);

/// <summary>A picture rendered by the browser as it appears on the page, as a data URL.</summary>
public sealed record RenderedImage(int Page, int Index, string DataUrl);

/// <summary>How completely Word has filled in a page; see <see cref="WordHtmlParser.Fill"/>.</summary>
public sealed record PageFill(int Paragraphs, int Filled, int Shells, int Characters, int Words, int FurnitureCharacters = 0);
