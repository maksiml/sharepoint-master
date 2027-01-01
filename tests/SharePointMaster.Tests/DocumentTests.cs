using SharePointMaster.Core.Documents;

namespace SharePointMaster.Tests;

/// <summary>
/// The Word for the web markup below is written by hand in the shape Word renders: a hidden text
/// layer of <c>p.ParagraphTextContent</c> paragraphs with <c>TextRun</c>/<c>NormalTextRun</c> spans.
/// </summary>
public class DocumentTests
{
    private static string Run(string text, string style = "", string runClass = "", string innerClass = "", string paraStyle = "") =>
        $"<span class=\"TextRun {runClass}\" style=\"{style}\"><span class=\"NormalTextRun {innerClass}\"{(paraStyle.Length > 0 ? $" data-ccp-parastyle=\"{paraStyle}\"" : "")}>{text}</span></span>";

    private static string P(string inner, string attributes = "", string style = "", string id = "1") =>
        $"<div class=\"ParagraphTrackItem\"><p class=\"ParagraphTextContent\" paraid=\"{id}\" {attributes} style=\"{style}\">{inner}<span class=\"EOP\">&nbsp;</span></p></div>";

    private static string Page(params string[] paragraphs) =>
        "<div class=\"Page\" aria-label=\"Page 1\"><div class=\"PageContent\">" + string.Concat(paragraphs) + "</div></div>";

    private static string Convert(params string[] pages) => Convert(new DocumentCapture { Url = "x", Pages = pages });

    private static string Convert(DocumentCapture capture) =>
        MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture).Markdown;

    private static string Marker(string text) =>
        $"<span class=\"ListMarkerWrappingSpan\"><span class=\"ListMarker\">{text}</span></span>";

    [Fact]
    public void Headings_styles_and_runs()
    {
        var md = Convert(Page(
            P(Run("Guide", paraStyle: "Title")),
            P(Run("A short subtitle", "font-style: italic;", paraStyle: "Subtitle")),
            P(Run("Before you arrive", paraStyle: "heading 1"), "role=\"heading\" aria-level=\"1\""),
            P(Run("Small print", "font-style: italic;", paraStyle: "heading 4"), "role=\"heading\" aria-level=\"4\""),
            P(Run("Book ") + Run("two days", "font-weight: bold;") + Run(" ahead, ") + Run("in writing", "font-style: italic;")
              + Run(" or ") + Run("never", "font-style: italic; font-weight: bold;") + Run(". Old rule ")
              + Run("ties", "text-decoration: line-through;", "Strikethrough") + Run(", ") + Run("shoes", "text-decoration: underline;", "Underlined")
              + Run(", 9 m") + Run("2", innerClass: "Superscript") + Run(", CO") + Run("2", innerClass: "Subscript")
              + Run(", type ") + Run("connect", "font-family: WordVisi_MSFontService, Consolas, monospace;") + Run(".")),
            P(Run("A calm visitor is safe.", "font-style: italic;", paraStyle: "Quote"))));

        Assert.Equal(
            "# Guide\n\n*A short subtitle*\n\n# Before you arrive\n\n#### Small print\n\n"
            + "Book **two days** ahead, *in writing* or ***never***. Old rule ~~ties~~, <u>shoes</u>, 9 m<sup>2</sup>, CO<sub>2</sub>, type `connect`.\n\n"
            + "> A calm visitor is safe.\n",
            md);
    }

    [Fact]
    public void Links_breaks_and_rules()
    {
        var md = Convert(Page(
            P(Run("Use the ") + "<a class=\"Hyperlink\" href=\"https://example.com/portal\">" + Run("portal", "text-decoration: underline;", "Underlined") + "</a>"
              + Run(", write to ") + "<a class=\"Hyperlink\" href=\"mailto:desk@example.com\">" + Run("desk@example.com") + "</a>"
              + Run(", see ") + "<a class=\"Hyperlink\" href=\"https://example.com/map\">" + Run("https://example.com/map") + "</a>"
              + Run(" and ") + "<a class=\"Hyperlink\" href=\"bookmark://_Toc1\">" + Run("late returns") + "</a>" + Run(".")),
            P(Run("Building A") + "<span class=\"LineBreakBlob BlobObject\"><span>&nbsp;</span><br></span>" + Run("Room 12"), id: "2"),
            "<div class=\"ParagraphTrackItem\"><p class=\"ParagraphTextContent\" paraid=\"3\">" + Run("Above the line") + "</p><div class=\"WACParagraphBorderContainer\"></div></div>"));

        Assert.Equal(
            "Use the [portal](https://example.com/portal), write to <mailto:desk@example.com>, see <https://example.com/map> and late returns.\n\n"
            + "Building A<br>Room 12\n\nAbove the line\n\n---\n",
            md);
    }

    [Fact]
    public void Nested_lists_number_as_word_shows_them()
    {
        var md = Convert(Page(
            P(Marker("\uF0B7") + Run("Cushioning"), style: "padding-left: 48px;", id: "1"),
            P(Marker("o") + Run("Paper"), style: "padding-left: 72px;", id: "2"),
            P(Marker("\uF0B7") + Run("Tape"), style: "padding-left: 48px;", id: "3"),
            P(Run("Then:"), id: "4"),
            P(Marker("1.") + Run("Fold"), style: "padding-left: 48px;", id: "5"),
            P(Marker("a.") + Run("Left"), style: "padding-left: 72px;", id: "6"),
            P(Marker("b.") + Run("Right"), style: "padding-left: 72px;", id: "7"),
            P(Marker("i.") + Run("Edge"), style: "padding-left: 96px;", id: "8"),
            P(Run("A second paragraph of Fold's step."), style: "margin-left: 48px;", id: "9"),
            P(Marker("2.") + Run("Seal"), style: "padding-left: 48px;", id: "10")));

        Assert.Equal(
            "- Cushioning\n  - Paper\n- Tape\n\nThen:\n\n"
            + "1. Fold\n   1. Left\n   2. Right\n      1. Edge\n\n   A second paragraph of Fold's step.\n2. Seal\n",
            md);
    }

    [Fact]
    public void Letters_continue_past_roman_lookalikes()
    {
        Assert.Equal(3, ListMarkers.Number("c."));
        Assert.Equal(1, ListMarkers.Number("i."));
        Assert.Equal(9, ListMarkers.Number("i.", previous: 8, previousWasLetter: true));
        Assert.Equal(4, ListMarkers.Number("iv)"));
        Assert.Equal(12, ListMarkers.Number("(12)"));
        Assert.Null(ListMarkers.Number("\uF0B7"));
    }

    [Fact]
    public void Tables_keep_merged_cells_and_join_across_pages()
    {
        static string Cell(string text, string attributes = "") =>
            $"<td {attributes}><div class=\"TableCellContent\"><div class=\"Track\">{P(Run(text))}</div></div></td>";

        var first = Page(
            "<table class=\"Table\"><tbody>"
            + "<tr aria-rowindex=\"1\">" + Cell("Season") + Cell("Weekly", "colspan=\"2\"") + "</tr>"
            + "<tr aria-rowindex=\"2\">" + Cell("Spring", "rowspan=\"2\"") + Cell("a|b") + Cell("") + "</tr>"
            + "</tbody></table>");
        var second = Page(
            "<table class=\"Table\"><tbody>"
            + "<tr aria-rowindex=\"1\" aria-hidden=\"true\">" + Cell("Season") + Cell("Weekly", "colspan=\"2\"") + "</tr>"
            + "<tr aria-rowindex=\"3\">" + Cell("12") + Cell("13") + "</tr>"
            + "</tbody></table>");

        Assert.Equal(
            "| Season | Weekly |  |\n| --- | --- | --- |\n| Spring | a\\|b |  |\n|  | 12 | 13 |\n",
            Convert(first, second));
    }

    [Fact]
    public void A_paragraph_split_by_a_page_break_is_joined_without_the_repeated_line()
    {
        var md = Convert(
            Page(P(Run("The planner scans the loan equipment behind the weighing "), id: "7")),
            Page(P(Run("loan equipment behind the weighing ") + Run("station, because errors grow."), id: "7")));

        Assert.Equal("The planner scans the loan equipment behind the weighing station, because errors grow.\n", md);
    }

    [Fact]
    public void Headers_footers_page_breaks_and_deleted_text_are_left_out()
    {
        var md = Convert(Page(
            "<div class=\"Header\"><div class=\"HeaderContent\">" + P(Run("Visitor guide"), id: "h") + "</div></div>",
            P(Run("The depot is open on ") + "<span class=\"TextRun\"><span class=\"NormalTextRun TrackChangeTextDeletion\">most </span></span>"
              + "<span class=\"TrackChangeTextInsertion TrackedChange\">" + Run("all ") + "</span>" + Run("days.")
              + "<span class=\"PageBreakBlob BlobObject\"><span class=\"PageBreakTextSpan\">Page Break</span></span>"),
            "<div class=\"ClientPaginationPageAdornmentContainer\"><div class=\"PageAdornmentNumberLabel\">1</div></div>"));

        Assert.Equal("The depot is open on all days.\n", md);
    }

    [Fact]
    public void Text_that_looks_like_markup_is_escaped()
    {
        var md = Convert(Page(
            P(Run("1. is not a list, and *stars*, _under_ [box] &lt;tag&gt; `tick` \\ stay text"), id: "1"),
            P(Run("- not a bullet"), id: "2"),
            P(Run("# not a heading"), id: "3")));

        Assert.Equal(
            "1\\. is not a list, and \\*stars\\*, \\_under\\_ \\[box\\] \\<tag> \\`tick\\` \\\\ stay text\n\n\\- not a bullet\n\n\\# not a heading\n",
            md);
    }

    [Fact]
    public void Consecutive_monospace_paragraphs_become_a_code_block()
    {
        const string mono = "font-family: WordVisi_MSFontService, Consolas, Consolas_EmbeddedFont, monospace;";
        var md = Convert(Page(
            P(Run("if (a < b)", mono), id: "1"),
            P(Run("  swap(a, b);", mono), id: "2"),
            P(Run("Done."), id: "3")));

        Assert.Equal("```\nif (a < b)\n  swap(a, b);\n```\n\nDone.\n", md);
    }

    [Fact]
    public void Pictures_are_saved_with_their_alt_text()
    {
        const string png = "data:image/png;base64,iVBORw0KGgo=";
        string Picture(string desc) =>
            $"<span class=\"WACImageContainer NoPadding BlobObject\"><span class=\"WACSvg\"><svg viewBox=\"0 0 10 10\"><desc>{desc}</desc><image width=\"10\" height=\"10\" x=\"0\" y=\"0\" href=\"{png}\"></image></svg></span></span>";

        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(
                P(Picture("Crates [north] | south, Picture"), id: "1"),
                P(Picture("Picture 702, Picture"), id: "2"),
                "<div class=\"ParagraphTrackItem\"><p class=\"ParagraphTextContent\" paraid=\"3\">" + Run("") + "</p>"
                + "<span class=\"WACImageGroupContainer\">" + Picture("Floating one, Picture") + "</span></div>")],
        };

        var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture);

        Assert.Equal(
            "![Crates north south](images/image-01.png)\n\n![](images/image-02.png)\n\n![Floating one](images/image-03.png)\n",
            result.Markdown);
        Assert.Equal(["images/image-01.png", "images/image-02.png", "images/image-03.png"], result.Images.Select(i => i.RelativePath));
    }

    [Fact]
    public void A_rendered_picture_replaces_the_original_data()
    {
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(P("<span class=\"WACImageContainer\"><svg><desc>Turned, Picture</desc><image href=\"data:image/png;base64,AAAA\"></image></svg></span>"))],
            Rendered = [new RenderedImage(1, 1, "data:image/jpeg;base64,/9j/")],
        };

        var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture);

        Assert.Equal("![Turned](images/image-01.jpg)\n", result.Markdown);
        Assert.Equal(new byte[] { 0xFF, 0xD8, 0xFF }, result.Images[0].Data);
    }

    [Fact]
    public void Notes_become_footnotes()
    {
        static string Mark(string kind, string text) =>
            $"<span class=\"TextRun {kind} FootnoteEndnoteWithHitArea BlobObject\"><span class=\"FootnoteEndnoteHitArea\"></span><span class=\"Superscript\">{text}</span></span>";

        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(P(Run("Cards last a year.") + Mark("Footnote", "1") + Run(" Fines were dropped.") + Mark("Endnote", "i")))],
            Footnotes = [new CapturedNote("1", "<p class=\"Paragraph\"><span class=\"TextRun BlobObject\"><span class=\"Superscript\">1</span></span>"
                                               + Run(" Temporary staff get ") + Run("three months", "font-weight: bold;") + Run(".") + "</p>")],
            Endnotes = [new CapturedNote("1", "<p class=\"Paragraph\"><span class=\"TextRun BlobObject\"><span class=\"Superscript\">i</span></span>" + Run(" After a vote.") + "</p>")],
        };

        Assert.Equal(
            "Cards last a year.[^1] Fines were dropped.[^i]\n\n[^1]: Temporary staff get **three months**.\n[^i]: After a vote.\n",
            Convert(capture));
    }

    [Fact]
    public void Comments_are_marked_where_they_end_and_listed_at_the_end()
    {
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(
                P(Run("All ") + Run("carriers", innerClass: "CommentStart CommentHighlightPipeRest CommentHighlightRest")
                  + Run(" must announce it.", innerClass: "CommentHighlightPipeRest"), id: "1"),
                P(Run("Visitors are welcome.", innerClass: "CommentStart"), id: "2"))],
            Comments =
            [
                new CapturedThread(false, [
                    new CapturedPost("Dana Reyes", "December 21, 2026 at 4:00 AM", "<p>Does this include <a href=\"https://example.com/c\">couriers</a>?</p>"),
                    new CapturedPost("Sam Ito", "December 22, 2026 at 9:15 PM", "<p><a class=\"atmention\">@Dana Reyes</a> yes</p>"),
                ]),
                new CapturedThread(true, [new CapturedPost("Sam Ito", "December 23, 2026 at 4:00 AM", "<p>Clear now.</p>")]),
            ],
            CommentsRead = true,
        };

        Assert.Equal(
            "All carriers[^c1] must announce it.\n\nVisitors are welcome.[^c2]\n\n## Comments\n\n"
            + "[^c1]: **Dana Reyes**, 2026-12-21: Does this include [couriers](https://example.com/c)?\n"
            + "    - **Sam Ito**, 2026-12-22: @Dana Reyes yes\n"
            + "[^c2]: *(resolved)* **Sam Ito**, 2026-12-23: Clear now.\n",
            Convert(capture));
    }

    [Fact]
    public void A_comment_inside_another_ends_the_outer_one_at_the_next_split()
    {
        const string hi = "CommentHighlightPipeRest CommentHighlightRest";
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(P(Run("One ") + Run("guard stays in the room ", innerClass: "CommentStart " + hi)
                            + Run("and a second one", innerClass: "CommentStart " + hi) + Run(" walks the halls", innerClass: hi)
                            + Run(" hourly.", innerClass: "CommentHighlightPipeRest")))],
            Comments =
            [
                new CapturedThread(false, [new CapturedPost("A", "Today", "<p>One</p>")]),
                new CapturedThread(false, [new CapturedPost("B", "Today", "<p>Two</p>")]),
            ],
        };

        var md = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture, new MarkdownOptions(Comments: true)).Markdown;

        Assert.StartsWith("One guard stays in the room and a second one[^c1] walks the halls[^c2] hourly.\n", md);
    }

    [Fact]
    public void More_comment_starts_than_threads_are_counted()
    {
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(P(Run("a", innerClass: "CommentStart") + Run(" b ") + Run("c", innerClass: "CommentStart")))],
            Comments = [new CapturedThread(false, [new CapturedPost("A", "Today", "<p>Hi</p>")])],
            CommentsRead = true,
        };

        var stats = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture).Stats;

        Assert.Equal((1, 1, 2), (stats.Comments, stats.CommentMarkers, stats.CommentStarts));
    }

    [Fact]
    public void The_indent_of_a_paragraph_wrapper_counts_for_list_nesting()
    {
        static string Item(string marker, string text, int wrapper, string id) =>
            $"<div class=\"OutlineElement\"><div class=\"ParaWrappingDiv\" style=\"margin-left: {wrapper}px;\"><p class=\"Paragraph\" paraid=\"{id}\" style=\"padding-left: 0px; margin-left: 24px;\">"
            + Marker(marker) + Run(text) + "</p></div></div>";

        var md = Convert(Page(Item("\uF0B7", "Outer", 24, "1"), Item("o", "Inner", 48, "2"), Item("\uF0B7", "Outer again", 24, "3")));

        Assert.Equal("- Outer\n  - Inner\n- Outer again\n", md);
    }

    [Fact]
    public void A_table_row_split_by_a_page_break_is_joined()
    {
        static string Row(int index, string a, string b, bool hidden = false) =>
            $"<tr aria-rowindex=\"{index}\"{(hidden ? " aria-hidden=\"true\"" : "")}><td><div class=\"TableCellContent\">{P(Run(a), id: "a" + index)}</div></td>"
            + $"<td><div class=\"TableCellContent\">{P(Run(b), id: "b" + index)}</div></td></tr>";

        var md = Convert(
            Page("<table class=\"Table\"><tbody>" + Row(1, "Item", "Steps") + Row(2, "Box", "Fold the ") + "</tbody></table>"),
            Page("<table class=\"Table\"><tbody>" + Row(1, "Item", "Steps", hidden: true) + Row(2, "", "lid twice") + Row(3, "Tape", "Cut") + "</tbody></table>"));

        Assert.Equal("| Item | Steps |\n| --- | --- |\n| Box | Fold the lid twice |\n| Tape | Cut |\n", md);
    }

    [Fact]
    public void A_split_paragraph_joins_across_an_empty_paragraph_at_the_page_end()
    {
        var md = Convert(
            Page(P(Run("Start of the text "), id: "9"), P(Run(""), id: "10")),
            Page(P(Run("and its end."), id: "9")));

        Assert.Equal("Start of the text and its end.\n", md);
    }

    [Fact]
    public void Comments_can_be_left_out()
    {
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(P(Run("Text", innerClass: "CommentStart CommentHighlightRest")))],
            Comments = [new CapturedThread(false, [new CapturedPost("A", "Today", "<p>Hi</p>")])],
        };

        var md = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture, new MarkdownOptions(Comments: false)).Markdown;

        Assert.Equal("Text\n", md);
    }

    [Theory]
    [InlineData("December 21, 2026 at 4:00 AM", "2026-12-21")]
    [InlineData("Dec 3, 2025", "2025-12-03")]
    [InlineData("Yesterday at 2:15 PM", "2026-12-29")]
    [InlineData("Today", "2026-12-30")]
    [InlineData("3 days ago", "2026-12-27")]
    [InlineData("December 31 at 9:00 AM", "2025-12-31")]
    [InlineData("sometime", "sometime")]
    public void Comment_dates(string shown, string expected) =>
        Assert.Equal(expected, CommentDates.Normalize(shown, new DateTime(2026, 12, 30, 12, 0, 0)));

    [Fact]
    public void Equations_become_linear_text()
    {
        const string m = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";
        Assert.Equal("a^2+b^2=c^2", MathText.Linear(
            $"<m:oMathPara {m}><m:oMath>"
            + "<m:sSup><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t>+</m:t></m:r>"
            + "<m:sSup><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t>=</m:t></m:r>"
            + "<m:sSup><m:e><m:r><m:t>c</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>"));
        Assert.Equal("(x+1)/(2y)", MathText.Linear(
            $"<m:oMath {m}><m:f><m:num><m:r><m:t>x+1</m:t></m:r></m:num><m:den><m:r><m:t>2y</m:t></m:r></m:den></m:f></m:oMath>"));
        Assert.Null(MathText.Linear("<not xml"));
    }

    [Theory]
    [InlineData("Holiday plan - draft 2.docx", "Holiday plan - draft 2")]
    [InlineData("Plan.docx - Microsoft Word Online", "Plan")]
    [InlineData("Notes - Word", "Notes")]
    [InlineData("  ", null)]
    public void Title_from_the_browser_tab(string tab, string? expected) =>
        Assert.Equal(expected, DocumentReader.Title(tab));

    [Fact]
    public void An_empty_document_gives_empty_markdown() =>
        Assert.Equal("", Convert(Page(P(Run("")))));
}
