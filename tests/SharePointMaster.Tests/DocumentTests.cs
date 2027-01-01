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

    [Fact]
    public void A_title_separated_by_an_en_dash_is_trimmed() =>
        Assert.Equal("Plan", DocumentReader.Title("Plan.docx \u2013 Word"));

    // ---- forms and layout tables ---------------------------------------------------------

    private static string Cell(string inner, string attributes = "") =>
        $"<td {attributes}><div class=\"TableCellContent\">{inner}</div></td>";

    private static string Tr(int index, params string[] cells) => $"<tr aria-rowindex=\"{index}\">{string.Concat(cells)}</tr>";

    private static string Tbl(params string[] rows) => "<table class=\"Table\"><tbody>" + string.Concat(rows) + "</tbody></table>";

    [Fact]
    public void Row_one_split_across_three_pages_is_one_row()
    {
        // A one-column layout table whose first row runs over three pages: every part starts with row 1.
        var md = Convert(
            Page(Tbl(Tr(1, Cell(P(Run("First part of the row."), id: "1"))))),
            Page(Tbl(Tr(1, Cell(P(Run("Second part."), id: "2"))))),
            Page(Tbl(Tr(1, Cell(P(Run("Third part."), id: "3"))), Tr(2, Cell(P(Run("Row two."), id: "4"))))));

        Assert.Equal("First part of the row.\n\nSecond part.\n\nThird part.\n\nRow two.\n", md);
    }

    [Fact]
    public void A_nested_table_split_inside_a_split_row_is_joined()
    {
        string Inner(params (int Index, string A, string B)[] rows) =>
            Tbl(rows.Select(r => Tr(r.Index, Cell(P(Run(r.A), id: "a" + r.Index)), Cell(P(Run(r.B), id: "b" + r.Index)))).ToArray());

        var md = Convert(
            Page(Tbl(Tr(1, Cell(P(Run("Metrics:"), id: "m") + Inner((1, "Metric", "Value"), (2, "Speed", "12")))))),
            Page(Tbl(Tr(1, Cell(Inner((3, "Weight", "4")))))));

        Assert.Equal("Metrics:\n\n| Metric | Value |\n| --- | --- |\n| Speed | 12 |\n| Weight | 4 |\n", md);
    }

    [Fact]
    public void A_form_keeps_its_label_rows_as_a_table_and_writes_full_width_rows_as_text()
    {
        var question = P(Marker("1.") + Run("Why is this needed?", "font-weight: bold;"), style: "padding-left: 24px;", id: "q");
        var md = Convert(Page(Tbl(
            Tr(1, Cell(P(Run("Name:", "font-weight: bold;"), id: "l1")), Cell(P(Run("Sample value"), id: "v1"))),
            Tr(2, Cell(P(Run("Team:", "font-weight: bold;"), id: "l2")), Cell(P(Run("Sample team"), id: "v2"))),
            Tr(3, Cell(question, "colspan=\"2\"")),
            Tr(4, Cell(P(Run("First answer line."), id: "a1") + P(Run("Second answer line."), id: "a2"), "colspan=\"2\"")))));

        Assert.Equal(
            "| **Name:** | Sample value |\n| --- | --- |\n| **Team:** | Sample team |\n\n1. **Why is this needed?**\n\nFirst answer line.\n\nSecond answer line.\n",
            md);
    }

    [Fact]
    public void Paragraphs_and_rows_repeated_by_overlapping_page_copies_are_read_once()
    {
        // Page 2 was copied from a slightly later layout than page 1: it repeats the start of the
        // split row (paragraphs a and b, and row 1 of the table) before going on.
        var md = Convert(
            Page(Tbl(
                Tr(1, Cell(P(Run("Label"), id: "l")), Cell(P(Run("Value"), id: "v"))),
                Tr(2, Cell(P(Run("Answer paragraph a."), id: "a") + P(Run("Answer paragraph b."), id: "b"), "colspan=\"2\"")))),
            Page(Tbl(
                Tr(1, Cell(P(Run("Label"), id: "l")), Cell(P(Run("Value"), id: "v"))),
                Tr(2, Cell(P(Run("Answer paragraph a."), id: "a") + P(Run("Answer paragraph b."), id: "b") + P(Run("Answer paragraph c."), id: "c"), "colspan=\"2\"")))));

        Assert.Equal("| Label | Value |\n| --- | --- |\n\nAnswer paragraph a.\n\nAnswer paragraph b.\n\nAnswer paragraph c.\n", md);
    }

    [Fact]
    public void A_cell_holding_only_an_empty_nested_table_writes_nothing_for_it()
    {
        var empty = Tbl(Tr(1, Cell(P(Run(""), id: "e1")), Cell(P(Run(""), id: "e2"))));
        var md = Convert(Page(Tbl(Tr(1, Cell(P(Run("Left"), id: "l")), Cell(empty)), Tr(2, Cell(P(Run("A"), id: "a")), Cell(P(Run("B"), id: "b"))))));

        Assert.Equal("| Left |  |\n| --- | --- |\n| A | B |\n", md);
        Assert.DoesNotContain("/", md);
    }

    [Fact]
    public void Columns_empty_in_every_row_are_dropped()
    {
        // Spans that add up to more columns than the table shows.
        var md = Convert(Page(Tbl(
            Tr(1, Cell(P(Run("Label"), id: "1"), "colspan=\"2\""), Cell(P(Run("Value"), id: "2"), "colspan=\"4\"")),
            Tr(2, Cell(P(Run("Other"), id: "3"), "colspan=\"2\""), Cell(P(Run("Text"), id: "4"), "colspan=\"4\"")))));

        Assert.Equal("| Label | Value |\n| --- | --- |\n| Other | Text |\n", md);
    }

    [Fact]
    public void A_two_level_list_in_a_cell_keeps_its_markers_and_levels()
    {
        var list = P(Run("Steps:"), id: "s")
                   + P(Marker("1)") + Run("Prepare"), style: "padding-left: 24px;", id: "1")
                   + P(Marker("a.") + Run("Read the notes"), style: "padding-left: 48px;", id: "2")
                   + P(Marker("b.") + Run("Ask"), style: "padding-left: 48px;", id: "3")
                   + P(Marker("2)") + Run("Send"), style: "padding-left: 24px;", id: "4");
        var md = Convert(Page(Tbl(Tr(1, Cell(P(Run("Task"), id: "t")), Cell(list)))));

        Assert.Equal("| Task | Steps:<br>1) Prepare<br>&nbsp;&nbsp;&nbsp;&nbsp;a. Read the notes<br>&nbsp;&nbsp;&nbsp;&nbsp;b. Ask<br>2) Send |\n| --- | --- |\n", md);
    }

    // ---- emphasis, headings, links ------------------------------------------------------

    [Fact]
    public void Bold_split_by_a_space_or_inside_a_word_is_tidied()
    {
        const string b = "font-weight: bold;";
        var md = Convert(Page(P(Run("Go", b) + Run(" ") + Run("here", b) + Run(", a ") + Run("strateg", b) + Run("y and best ") + Run("practice", b) + Run("s."))));

        Assert.Equal("**Go here**, a **strategy** and best **practices**.\n", md);
    }

    [Fact]
    public void Large_text_becomes_a_heading_only_when_asked()
    {
        var capture = new DocumentCapture
        {
            Url = "x",
            Pages = [Page(
                P(Run("Form Template", "font-size: 20pt; font-weight: bold;"), id: "1"),
                P(Run("Body text in the usual size.", "font-size: 10pt;"), id: "2"),
                P(Run("Sample Section", "font-size: 16pt;"), id: "3"),
                P(Run("More body text, long enough to set the body size.", "font-size: 10pt;"), id: "4"))],
        };
        var model = WordHtmlParser.Parse(capture);

        Assert.StartsWith("**Form Template**\n", MarkdownWriter.Write(model, capture).Markdown);
        Assert.Equal(
            "# Form Template\n\nBody text in the usual size.\n\n## Sample Section\n\nMore body text, long enough to set the body size.\n",
            MarkdownWriter.Write(model, capture, new MarkdownOptions(InferHeadings: true)).Markdown);
    }

    [Theory]
    [InlineData("https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.com%2Fa%3Fb%3D1&data=x&reserved=0", "https://example.com/a?b=1")]
    [InlineData("https://example.com/page", "https://example.com/page")]
    [InlineData("bookmark://_Toc1", "bookmark://_Toc1")]
    public void Safe_links_are_unwrapped(string href, string expected) =>
        Assert.Equal(expected, WordHtmlParser.LinkTarget(href));

    // ---- completeness -------------------------------------------------------------------

    [Fact]
    public void Paragraph_shells_and_missing_words_make_a_capture_incomplete()
    {
        var shell = "<div class=\"ParagraphTrackItem\"><p class=\"ParagraphTextContent\" paraid=\"9\"></p></div>";
        var filled = new DocumentCapture { Url = "x", WordCount = 4, PageCount = 1, Pages = [Page(P(Run("Four words are here.")))] };
        var shells = filled with { Pages = [Page(P(Run("Four words")), shell)] };
        var fewer = filled with { WordCount = 40 };

        Assert.True(DocumentCompleteness.Check(filled).Complete);
        Assert.Equal([1], DocumentCompleteness.Check(shells).IncompletePages);
        Assert.False(DocumentCompleteness.Check(fewer).Complete);
        Assert.Contains("4 of the 40 words", DocumentCompleteness.Check(fewer).Warning());
    }

    [Fact]
    public void The_fullest_copy_of_a_page_is_kept()
    {
        var empty = WordHtmlParser.Fill(Page("<div class=\"ParagraphTrackItem\"><p class=\"ParagraphTextContent\"></p></div>"));
        var full = WordHtmlParser.Fill(Page(P(Run("Filled in now."))));

        Assert.Equal((1, 0, 1), (empty.Paragraphs, empty.Filled, empty.Shells));
        Assert.True(DocumentReader.Better(full, empty));
        Assert.False(DocumentReader.Better(empty, full));
        Assert.True(DocumentReader.Thin(empty));
        Assert.False(DocumentReader.Thin(full));
    }
}
