namespace SharePointMaster.Core.Documents;

/// <summary>A document as a sequence of blocks, independent of how Word laid it out.</summary>
public sealed record DocumentModel(IReadOnlyList<Block> Blocks);

public abstract record Block;

public enum ParagraphKind
{
    Normal,
    Title,
    Subtitle,
    Heading,
    Quote,
    Caption,
    Code,
    TocEntry,
}

/// <summary>A list item's marker as Word showed it, and how far the item is indented.</summary>
/// <param name="Marker">The marker text: a bullet glyph, "1.", "a)", "iv." and so on.</param>
/// <param name="Indent">The item's left indent in pixels; deeper items have larger indents.</param>
public sealed record ListInfo(string Marker, double Indent)
{
    public bool Ordered => ListMarkers.Number(Marker) is not null;
}

/// <param name="Level">Heading level (1-6), or the table-of-contents level.</param>
/// <param name="RuleAfter">A border under the paragraph, shown as a horizontal line.</param>
/// <param name="Id">Word's paragraph id: a paragraph split by a page break has the same id on both pages.</param>
/// <param name="Indent">The left indent in pixels, to tell a list item's second paragraph.</param>
/// <param name="FontSize">The smallest font size of the paragraph's text, in points (0 when unknown).</param>
public sealed record Paragraph(
    ParagraphKind Kind,
    IReadOnlyList<Inline> Inlines,
    int Level = 0,
    ListInfo? List = null,
    bool RuleAfter = false,
    string? Id = null,
    double Indent = 0,
    double FontSize = 0) : Block
{
    public bool IsEmpty => Inlines.All(i => i is TextRun { Text: var t } && string.IsNullOrWhiteSpace(t));
}

public sealed record Table(IReadOnlyList<TableRow> Rows) : Block
{
    public int ColumnCount => Rows.Count == 0 ? 0 : Rows.Max(r => r.Cells.Sum(c => c.ColSpan));
}

/// <param name="Index">The row's position in the whole table (Word's aria-rowindex), when known.</param>
/// <param name="Repeated">A header row Word repeats on a following page.</param>
public sealed record TableRow(IReadOnlyList<TableCell> Cells, int? Index = null, bool Repeated = false);

public sealed record TableCell(IReadOnlyList<Block> Blocks, int ColSpan = 1, int RowSpan = 1);

/// <summary>A line on its own (Word's horizontal line).</summary>
public sealed record Rule : Block;

public abstract record Inline;

[Flags]
public enum TextStyle
{
    None = 0,
    Bold = 1,
    Italic = 2,
    Underline = 4,
    Strike = 8,
    Superscript = 16,
    Subscript = 32,
    Code = 64,
}

public sealed record TextRun(string Text, TextStyle Style = TextStyle.None) : Inline;

public sealed record Link(string Href, IReadOnlyList<Inline> Inlines) : Inline;

public sealed record LineBreak : Inline;

/// <summary>A picture: its alt text and the image data as Word sent it (a data URL).</summary>
/// <param name="Page">The page it is on, and its position among the pictures on that page,
/// to match pictures the browser had to render as shown.</param>
public sealed record Picture(string? Alt, string? DataUrl, int Page = 0, int IndexOnPage = 0) : Inline;

public enum NoteKind
{
    Footnote,
    Endnote,
}

/// <summary>A footnote or endnote mark, by its position among notes of its kind.</summary>
public sealed record NoteRef(NoteKind Kind, int Number, string Mark) : Inline;

/// <summary>Where a comment ends: the place for its marker.</summary>
public sealed record CommentRef(int Number) : Inline;
