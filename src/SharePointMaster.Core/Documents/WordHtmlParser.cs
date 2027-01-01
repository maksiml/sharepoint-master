using System.Globalization;
using System.Text.RegularExpressions;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;

namespace SharePointMaster.Core.Documents;

/// <summary>
/// Turns the pages Word for the web renders into a <see cref="DocumentModel"/>.
/// Word paints the text on a canvas but keeps a hidden copy of each paragraph in the page for
/// screen readers and selection; that copy carries the structure: heading levels, paragraph styles,
/// list markers, run formatting, links, tables, pictures, note marks and comment highlights.
/// </summary>
public static partial class WordHtmlParser
{
    private static readonly HtmlParser Html = new();

    /// <summary>Classes whose element and contents are never document text.</summary>
    private static readonly string[] Skipped =
    [
        "EOP", "ListMarkerWrappingSpan", "TrackChangeTextDeletion", "TrackChangeTextDeletionMarker",
        "Vanish", "caretForCanvas", "HighlightsContainer", "WACImageOverlay", "FootnoteEndnoteHitArea",
        "WordExpandCollapseIndicatorContainer", "ContentControlBoundarySink",
        "WordBookmarkSvgIndicatorContainer", "HintContainer", "PageElementHintMargin", "PageBreakBlob", "SectionBreakBlob",
        "ColumnBreakBlob",
    ];

    /// <summary>Containers of page furniture: headers, footers, page numbers.</summary>
    private static readonly string[] Furniture =
    [
        "Header", "Footer", "HeaderContent", "FooterContent", "ClientPaginationPageAdornmentContainer",
        "PageAdornmentNumberLabel",
    ];

    [GeneratedRegex(@"^heading (\d)$")]
    private static partial Regex HeadingStyle();

    [GeneratedRegex(@"^toc (\d)$")]
    private static partial Regex TocStyle();

    [GeneratedRegex(@",\s*(Picture|Chart( element)?|Shape|SmartArt( diagram| graphic)?|Graphic|Text ?box|Image|Diagram|Drawing|Equation)$", RegexOptions.IgnoreCase)]
    private static partial Regex AltKindSuffix();

    [GeneratedRegex(@"^(Picture|Image|Chart|Graphic|Diagram|Rectangle|Text Box|TextBox|Shape)\s*\d*$", RegexOptions.IgnoreCase)]
    private static partial Regex DefaultName();

    public static DocumentModel Parse(DocumentCapture capture)
    {
        var state = new ParseState();
        var blocks = new List<Block>();
        for (var i = 0; i < capture.Pages.Count; i++)
        {
            var document = Html.ParseDocument("<html><body>" + capture.Pages[i] + "</body></html>");
            state.Page = i + 1;
            state.PictureOnPage = 0;
            var pageBlocks = new List<Block>();
            var content = document.QuerySelector(".PageContent") ?? document.Body!;
            Walk(content, pageBlocks, state);
            Append(blocks, pageBlocks);
        }

        return new DocumentModel(JoinTables(blocks));
    }

    /// <summary>
    /// How completely Word has filled in a page: its paragraphs (headers and footers left out),
    /// those with text, the shells Word has laid out but not yet filled (no runs, no paragraph
    /// mark), and the characters and words of text.
    /// </summary>
    public static PageFill Fill(string pageHtml)
    {
        var document = Html.ParseDocument("<html><body>" + pageHtml + "</body></html>");
        var content = document.QuerySelector(".PageContent") ?? document.Body!;
        int paragraphs = 0, filled = 0, shells = 0, characters = 0, words = 0, furniture = 0;
        foreach (var p in content.QuerySelectorAll("p.ParagraphTextContent, p.Paragraph"))
        {
            if (InFurniture(p))
            {
                furniture += p.TextContent.Count(c => !char.IsWhiteSpace(c) && c != '\u00A0');
                continue;
            }

            paragraphs++;
            var text = string.Concat(p.QuerySelectorAll(".TextRun").Where(r => r.ParentElement?.Closest(".TextRun") is null)
                .Select(r => r.TextContent)).Replace('\u00A0', ' ');
            var visible = text.Count(c => !char.IsWhiteSpace(c));
            if (visible > 0)
            {
                filled++;
                characters += visible;
                words += text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
            }
            else if (p.QuerySelector(".WACImageContainer, .MathEquationContainer") is not null)
            {
                filled++;
            }
            else if (p.QuerySelector(".TextRun, .EOP") is null)
            {
                shells++;
            }
        }

        return new PageFill(paragraphs, filled, shells, characters, words, furniture);
    }

    private static bool InFurniture(IElement e)
    {
        for (var parent = e.ParentElement; parent is not null; parent = parent.ParentElement)
        {
            if (HasAny(parent, Furniture)) return true;
        }

        return false;
    }

    /// <summary>Parses the HTML of one note as the note panel shows it, without its own mark.</summary>
    public static IReadOnlyList<Block> ParseNote(string html)
    {
        var document = Html.ParseDocument("<html><body>" + html + "</body></html>");
        var state = new ParseState { InNote = true };
        var blocks = new List<Block>();
        Walk(document.Body!, blocks, state);
        return blocks;
    }

    /// <summary>
    /// Adds a page's blocks, joining a paragraph a page break split in two. The parts share
    /// Word's paragraph id; the part on the new page is near its top, the first part near the end
    /// of the page before (empty paragraphs or a picture may come between).
    /// </summary>
    private static void Append(List<Block> blocks, List<Block> page)
    {
        var start = blocks.Count;
        for (var i = 0; i < page.Count; i++)
        {
            // A table that ends one page and a table that starts the next are one table: Word keeps a
            // paragraph between two tables, and it would be on one of the pages.
            if (i == 0 && page[0] is Table nextPart && start > 0 && blocks[start - 1] is Table firstPart)
            {
                blocks[start - 1] = Merge(firstPart, nextPart);
                continue;
            }

            if (page[i] is Paragraph { Id: { } id } next)
            {
                var at = -1;
                for (var j = start - 1; j >= 0; j--)
                {
                    if (blocks[j] is Paragraph { Id: { } previousId } && previousId == id) { at = j; break; }
                }

                // The copies of two pages can come from slightly different layouts, so the top of a
                // page can repeat paragraphs already read at the end of the one before: each
                // paragraph has its own id, and one whose text was already read is left out.
                if (at >= 0 && Contains(PlainText(((Paragraph)blocks[at]).Inlines), PlainText(next.Inlines))) continue;

                if (at >= 0 && at >= start - 3 && i < 3)
                {
                    var previous = (Paragraph)blocks[at];
                    blocks[at] = previous with { Inlines = [.. previous.Inlines, .. DropRepeat(previous.Inlines, next.Inlines)] };
                    continue;
                }
            }

            blocks.Add(page[i]);
        }
    }

    private static string PlainText(IReadOnlyList<Inline> inlines) => string.Concat(inlines.Select(i => i switch
    {
        TextRun run => run.Text,
        Link link => PlainText(link.Inlines),
        _ => "",
    }));

    /// <summary>Whether a paragraph's text (spaces aside) is already in another's.</summary>
    private static bool Contains(string earlier, string later)
    {
        static string Squeeze(string s) => string.Concat(s.Where(c => !char.IsWhiteSpace(c)));
        var part = Squeeze(later);
        return part.Length > 0 && Squeeze(earlier).Contains(part, StringComparison.Ordinal);
    }

    /// <summary>
    /// The part of a paragraph on the next page can start with the last line of the part before
    /// it. Drops that repeated text from the start of the second part.
    /// </summary>
    internal static IReadOnlyList<Inline> DropRepeat(IReadOnlyList<Inline> previous, IReadOnlyList<Inline> next)
    {
        // A picture at the end of the first part can be repeated at the start of the second.
        if (next.FirstOrDefault(i => i is not TextRun { Text: var t } || t.Trim().Length > 0) is Picture repeated
            && previous.LastOrDefault(i => i is not TextRun { Text: var u } || u.Trim().Length > 0) is Picture last
            && repeated.DataUrl == last.DataUrl)
        {
            var at = next.ToList().IndexOf(repeated);
            next = next.Skip(at + 1).ToList();
        }

        var before = string.Concat(previous.OfType<TextRun>().Select(r => r.Text));
        var after = string.Concat(next.TakeWhile(i => i is TextRun).OfType<TextRun>().Select(r => r.Text));
        var repeat = 0;
        for (var k = Math.Min(before.Length, after.Length); k >= 12; k--)
        {
            if (before.EndsWith(after[..k], StringComparison.Ordinal)) { repeat = k; break; }
        }

        if (repeat == 0) return next;
        var result = new List<Inline>();
        foreach (var inline in next)
        {
            if (repeat > 0 && inline is TextRun run)
            {
                if (run.Text.Length <= repeat) { repeat -= run.Text.Length; continue; }
                result.Add(run with { Text = run.Text[repeat..] });
                repeat = 0;
                continue;
            }

            result.Add(inline);
        }

        return result;
    }

    /// <summary>
    /// Joins the parts of a table split by a page break: the part on the next page starts with
    /// Word's repeated header row (hidden from screen readers) or with a row index above 1.
    /// </summary>
    private static List<Block> JoinTables(List<Block> blocks)
    {
        var result = new List<Block>();
        foreach (var block in blocks)
        {
            if (block is Table next && result.Count > 0 && result[^1] is Table previous && Continues(next))
            {
                result[^1] = Merge(previous, next);
                continue;
            }

            result.Add(block is Table t ? new Table([.. t.Rows.Where(r => !r.Repeated || r == t.Rows[0])]) : block);
        }

        return result;

        static bool Continues(Table table)
        {
            if (table.Rows.Count == 0) return false;
            if (table.Rows[0].Repeated) return true;
            return table.Rows[0].Index is > 1;
        }
    }

    /// <summary>
    /// The rows of a table and of its part on the next page. Word's repeated header row is dropped;
    /// a row a page break split in two (both parts carry the same row index) is joined cell by cell.
    /// </summary>
    private static Table Merge(Table previous, Table next)
    {
        var rows = previous.Rows.ToList();
        foreach (var row in next.Rows.Where(r => !r.Repeated))
        {
            // A row already read (the copies of two pages can overlap).
            if (row.Index is { } seen && rows.Count > 0 && rows[^1].Index is { } last && seen < last) continue;

            if (row.Index is { } index && rows.Count > 0 && rows[^1].Index == index && rows[^1].Cells.Count == row.Cells.Count)
            {
                var top = rows[^1];
                rows[^1] = top with
                {
                    Cells = top.Cells.Zip(row.Cells, (a, b) => a with { Blocks = JoinBlocks(a.Blocks, b.Blocks) }).ToList(),
                };
                continue;
            }

            rows.Add(row);
        }

        return new Table(rows);
    }

    /// <summary>
    /// The blocks of a table cell split by a page break: a split paragraph, and a split table
    /// nested in the cell, are joined.
    /// </summary>
    private static IReadOnlyList<Block> JoinBlocks(IReadOnlyList<Block> first, IReadOnlyList<Block> second)
    {
        var blocks = first.ToList();
        Append(blocks, second.ToList());
        return blocks;
    }

    private sealed class ParseState
    {
        public int Page;
        public int PictureOnPage;
        public int Footnotes;
        public int Endnotes;
        public int Comments;

        /// <summary>The last comment started while another was open.</summary>
        public bool Nested;
        public bool InNote;
    }

    private static void Walk(IElement element, List<Block> blocks, ParseState state)
    {
        foreach (var child in element.Children)
        {
            if (HasAny(child, Furniture)) continue;

            if (child.LocalName == "table" && child.ClassList.Contains("Table"))
            {
                blocks.Add(ParseTable(child, state));
                continue;
            }

            if (child.LocalName == "p" && (child.ClassList.Contains("ParagraphTextContent") || child.ClassList.Contains("Paragraph")))
            {
                blocks.Add(ParseParagraph(child, state));
                continue;
            }

            Walk(child, blocks, state);
        }
    }

    private static Table ParseTable(IElement table, ParseState state)
    {
        var rows = new List<TableRow>();
        foreach (var tr in RowsOf(table))
        {
            var cells = new List<TableCell>();
            foreach (var td in tr.Children.Where(c => c.LocalName is "td" or "th"))
            {
                var cellBlocks = new List<Block>();
                Walk(td, cellBlocks, state);
                cells.Add(new TableCell(cellBlocks, Int(td.GetAttribute("colspan")) ?? 1, Int(td.GetAttribute("rowspan")) ?? 1));
            }

            rows.Add(new TableRow(cells, Int(tr.GetAttribute("aria-rowindex")), tr.GetAttribute("aria-hidden") == "true"));
        }

        return new Table(rows);
    }

    private static IEnumerable<IElement> RowsOf(IElement table)
    {
        foreach (var child in table.Children)
        {
            if (child.LocalName == "tr") yield return child;
            else if (child.LocalName is "tbody" or "thead" or "tfoot")
            {
                foreach (var tr in child.Children.Where(c => c.LocalName == "tr")) yield return tr;
            }
        }
    }

    private static Paragraph ParseParagraph(IElement p, ParseState state)
    {
        var style = p.QuerySelector("[data-ccp-parastyle]")?.GetAttribute("data-ccp-parastyle")?.Trim().ToLowerInvariant() ?? "";
        var kind = ParagraphKind.Normal;
        var level = 0;
        if (p.GetAttribute("role") == "heading" && Int(p.GetAttribute("aria-level")) is { } ariaLevel)
        {
            (kind, level) = (ParagraphKind.Heading, ariaLevel);
        }
        else if (HeadingStyle().Match(style) is { Success: true } h)
        {
            (kind, level) = (ParagraphKind.Heading, int.Parse(h.Groups[1].Value, CultureInfo.InvariantCulture));
        }
        else if (TocStyle().Match(style) is { Success: true } toc)
        {
            (kind, level) = (ParagraphKind.TocEntry, int.Parse(toc.Groups[1].Value, CultureInfo.InvariantCulture));
        }
        else
        {
            kind = style switch
            {
                "title" => ParagraphKind.Title,
                "subtitle" => ParagraphKind.Subtitle,
                "quote" or "intense quote" => ParagraphKind.Quote,
                "caption" => ParagraphKind.Caption,
                _ => ParagraphKind.Normal,
            };
        }

        var css = Css(p.GetAttribute("style"));
        var indent = (Px(css.GetValueOrDefault("padding-left")) ?? 0) + (Px(css.GetValueOrDefault("margin-left")) ?? 0);
        // In the HTML form of a paragraph (p.Paragraph) part of the indent is on its wrapper.
        if (p.ParentElement is { } wrapper && wrapper.ClassList.Contains("ParaWrappingDiv"))
        {
            indent += Px(Css(wrapper.GetAttribute("style")).GetValueOrDefault("margin-left")) ?? 0;
        }
        ListInfo? list = null;
        if (p.QuerySelector(".ListMarker") is { } marker)
        {
            list = new ListInfo(Clean(marker.TextContent).Trim(), indent);
        }

        var inlines = new List<Inline>();
        var open = new List<int>();
        ReadInlines(p, inlines, state, TextStyle.None, open, kind == ParagraphKind.TocEntry);
        foreach (var number in open) inlines.Add(new CommentRef(number));

        // A floating picture sits next to the paragraph it is anchored to, not inside it.
        if (p.ParentElement is { } holder)
        {
            var floating = holder.Children.Where(c => c.ClassList.Contains("WACImageGroupContainer"))
                .SelectMany(g => g.QuerySelectorAll(".WACImageContainer")).Select(c => (Inline)ReadPicture(c, state)).ToList();
            inlines.InsertRange(0, floating);
        }

        if (state.InNote) inlines = DropNoteMark(inlines);
        if (kind == ParagraphKind.Normal && IsCode(inlines))
        {
            kind = ParagraphKind.Code;
            inlines = inlines.Select(i => i is TextRun r ? r with { Style = r.Style & ~TextStyle.Code } : i).ToList();
        }

        // A heading keeps its number (outline numbering) as text, as Word shows it.
        if (list is not null && kind is ParagraphKind.Heading or ParagraphKind.Title)
        {
            inlines.Insert(0, new TextRun(list.Marker + " "));
            list = null;
        }

        var rule = p.ParentElement?.QuerySelector(":scope > .WACParagraphBorderContainer") is not null;
        return new Paragraph(kind, inlines, level, list, rule, p.GetAttribute("paraid"), indent, FontSize(p));
    }

    /// <summary>The smallest font size, in points, of the runs with text (0 when none is given).</summary>
    private static double FontSize(IElement p)
    {
        var sizes = p.QuerySelectorAll(".TextRun")
            .Where(r => r.ParentElement?.Closest(".TextRun") is null && r.TextContent.Trim().Trim('\u00A0').Length > 0)
            .Select(r => Points(Css(r.GetAttribute("style")).GetValueOrDefault("font-size")))
            .Where(s => s is > 0).Select(s => s!.Value).ToList();
        return sizes.Count == 0 ? 0 : sizes.Min();
    }

    private static double? Points(string? size)
    {
        if (size is null) return null;
        size = size.Trim();
        if (size.EndsWith("pt", StringComparison.OrdinalIgnoreCase)
            && double.TryParse(size[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var pt)) return pt;
        if (size.EndsWith("px", StringComparison.OrdinalIgnoreCase)
            && double.TryParse(size[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var px)) return px * 0.75;
        return null;
    }

    /// <summary>
    /// The address a link leads to. A mail-security redirect (Microsoft Defender Safe Links) is
    /// unwrapped to the address it protects.
    /// </summary>
    internal static string LinkTarget(string href)
    {
        if (!Uri.TryCreate(href, UriKind.Absolute, out var uri)
            || !uri.Host.EndsWith(".safelinks.protection.outlook.com", StringComparison.OrdinalIgnoreCase)) return href;
        foreach (var pair in uri.Query.TrimStart('?').Split('&'))
        {
            var eq = pair.IndexOf('=');
            if (eq > 0 && pair[..eq].Equals("url", StringComparison.OrdinalIgnoreCase))
            {
                var target = Uri.UnescapeDataString(pair[(eq + 1)..].Replace('+', ' '));
                if (Uri.TryCreate(target, UriKind.Absolute, out _)) return target;
            }
        }

        return href;
    }

    /// <summary>The note panel starts each note with its own mark, in superscript.</summary>
    private static List<Inline> DropNoteMark(List<Inline> inlines)
    {
        var first = inlines.FindIndex(i => i is not TextRun { Text: "" });
        if (first >= 0 && inlines[first] is TextRun { Style: var s } && s.HasFlag(TextStyle.Superscript))
        {
            inlines.RemoveAt(first);
            if (first < inlines.Count && inlines[first] is TextRun next) inlines[first] = next with { Text = next.Text.TrimStart() };
        }

        return inlines;
    }

    private static bool IsCode(List<Inline> inlines)
    {
        var runs = inlines.OfType<TextRun>().Where(r => r.Text.Trim().Length > 0).ToList();
        return runs.Count > 0 && runs.Count == inlines.Count(i => i is not TextRun || ((TextRun)i).Text.Trim().Length > 0)
               && runs.All(r => r.Style.HasFlag(TextStyle.Code));
    }

    private static void ReadInlines(INode node, List<Inline> inlines, ParseState state, TextStyle style, List<int> open, bool toc)
    {
        foreach (var child in node.ChildNodes)
        {
            if (child is IText text)
            {
                if (text.Data.Length > 0) AddText(inlines, Clean(text.Data), style, open);
                continue;
            }

            if (child is not IElement e) continue;
            if (HasAny(e, Skipped)) continue;
            if (e.LocalName is "svg" or "canvas" or "script" or "style") continue;

            if (e.ClassList.Contains("CommentStart"))
            {
                state.Comments++;
                if (!HasHighlight(e) && open.Count == 0 && !e.ClassList.Contains("WACImageContainer"))
                {
                    // A resolved comment is not highlighted: its marker goes after this run.
                    ReadElement(e, inlines, state, style, [], toc);
                    inlines.Add(new CommentRef(state.Comments));
                    continue;
                }

                state.Nested = open.Count > 0;
                open.Add(state.Comments);
            }
            else if (open.Count > 0 && IsTextRun(e) && !HasHighlight(e) && e.TextContent.Length > 0)
            {
                foreach (var number in open) inlines.Add(new CommentRef(number));
                open.Clear();
                state.Nested = false;
            }
            else if (state.Nested && open.Count > 1 && IsTextRun(e) && e.TextContent.Length > 0)
            {
                // Word splits runs where a comment's range starts or ends. After a comment that
                // started inside another, the next split, with no start, is where the older one ends.
                inlines.Add(new CommentRef(open[0]));
                open.RemoveAt(0);
                state.Nested = false;
            }

            ReadElement(e, inlines, state, style, open, toc);
        }
    }

    private static void ReadElement(IElement e, List<Inline> inlines, ParseState state, TextStyle style, List<int> open, bool toc)
    {
        if (e.LocalName == "a" && e.ClassList.Contains("Hyperlink"))
        {
            var inner = new List<Inline>();
            ReadInlines(e, inner, state, style, open, toc);
            var href = LinkTarget(e.GetAttribute("href") ?? "");
            inlines.Add(new Link(href, inner.Select(i => i is TextRun r ? r with { Style = r.Style & ~TextStyle.Underline } : i).ToList()));
            return;
        }

        if (e.ClassList.Contains("LineBreakBlob"))
        {
            inlines.Add(new LineBreak());
            return;
        }

        if (e.ClassList.Contains("TabRun") || e.ClassList.Contains("TabChar"))
        {
            if (toc) inlines.Add(new TextRun("\t"));
            else AddText(inlines, " ", style, open);
            return;
        }

        if (e.ClassList.Contains("FootnoteEndnoteWithHitArea"))
        {
            var endnote = e.ClassList.Contains("Endnote");
            var number = endnote ? ++state.Endnotes : ++state.Footnotes;
            inlines.Add(new NoteRef(endnote ? NoteKind.Endnote : NoteKind.Footnote, number, Clean(e.TextContent).Trim()));
            return;
        }

        if (e.ClassList.Contains("WACImageContainer"))
        {
            inlines.Add(ReadPicture(e, state));
            return;
        }

        if (e.ClassList.Contains("MathEquationContainer"))
        {
            var raw = e.QuerySelector(".RawEquation")?.TextContent;
            var linear = raw is null ? null : MathText.Linear(raw);
            if (linear is not null) AddText(inlines, linear, style, open);
            return;
        }

        ReadInlines(e, inlines, state, Apply(e, style), open, toc);
    }

    private static Picture ReadPicture(IElement container, ParseState state)
    {
        state.PictureOnPage++;
        var alt = container.QuerySelector("desc")?.TextContent
                  ?? container.QuerySelector("img[alt]")?.GetAttribute("alt")
                  ?? container.QuerySelector("[aria-label]")?.GetAttribute("aria-label");
        alt = alt is null ? null : AltKindSuffix().Replace(alt.Trim(), "").Trim();
        if (alt is not null && (alt.Length == 0 || DefaultName().IsMatch(alt))) alt = null;

        var data = container.QuerySelector("image[href^='data:']")?.GetAttribute("href")
                   ?? container.QuerySelector("image")?.GetAttribute("xlink:href")
                   ?? container.QuerySelector("img[src^='data:']")?.GetAttribute("src");
        return new Picture(alt, data, state.Page, state.PictureOnPage);
    }

    private static void AddText(List<Inline> inlines, string text, TextStyle style, List<int> open)
    {
        if (inlines.Count > 0 && inlines[^1] is TextRun last && last.Style == style)
        {
            inlines[^1] = last with { Text = last.Text + text };
        }
        else
        {
            inlines.Add(new TextRun(text, style));
        }
    }

    /// <summary>The innermost span of a run, which carries the comment highlight classes.</summary>
    private static bool IsTextRun(IElement e) => e.ClassList.Contains("NormalTextRun");

    /// <summary>
    /// Whether a run is part of a comment's highlighted text. The "Pipe" classes only draw the bar
    /// in the margin beside a paragraph that has a comment.
    /// </summary>
    private static bool HasHighlight(IElement e) => e.ClassList.Any(c =>
        (c.StartsWith("CommentHighlight", StringComparison.Ordinal) && !c.Contains("Pipe", StringComparison.Ordinal))
        || c.StartsWith("CommentBlobHighlight", StringComparison.Ordinal));

    /// <summary>The formatting an element adds to the text inside it.</summary>
    private static TextStyle Apply(IElement e, TextStyle style)
    {
        if (e.ClassList.Contains("Superscript")) style |= TextStyle.Superscript;
        if (e.ClassList.Contains("Subscript")) style |= TextStyle.Subscript;
        if (e.ClassList.Contains("Strikethrough")) style |= TextStyle.Strike;

        var css = e.GetAttribute("style");
        if (string.IsNullOrEmpty(css) || !e.ClassList.Contains("TextRun")) return style;
        var map = Css(css);
        if (map.GetValueOrDefault("font-weight") is "bold" or "700" or "800" or "900") style |= TextStyle.Bold;
        if (map.GetValueOrDefault("font-style") is "italic" or "oblique") style |= TextStyle.Italic;
        var decoration = map.GetValueOrDefault("text-decoration") ?? "";
        if (decoration.Contains("underline")) style |= TextStyle.Underline;
        if (decoration.Contains("line-through")) style |= TextStyle.Strike;
        var align = map.GetValueOrDefault("vertical-align") ?? "";
        if (align is "super") style |= TextStyle.Superscript;
        if (align is "sub") style |= TextStyle.Subscript;
        if (IsMonospace(map.GetValueOrDefault("font-family"))) style |= TextStyle.Code;
        return style;
    }

    /// <summary>Word names its font service first; the document's font comes after it.</summary>
    private static bool IsMonospace(string? family)
    {
        if (family is null) return false;
        var first = family.Split(',').Select(f => f.Trim().Trim('"', '\'')).FirstOrDefault(f => !f.StartsWith("WordVisi", StringComparison.Ordinal));
        return first is not null && (first.StartsWith("Consolas", StringComparison.OrdinalIgnoreCase)
                                     || first.StartsWith("Courier", StringComparison.OrdinalIgnoreCase)
                                     || first.StartsWith("Lucida Console", StringComparison.OrdinalIgnoreCase)
                                     || first.StartsWith("Cascadia", StringComparison.OrdinalIgnoreCase)
                                     || first.Equals("monospace", StringComparison.OrdinalIgnoreCase));
    }

    internal static Dictionary<string, string> Css(string? style)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrEmpty(style)) return map;
        foreach (var part in SplitCss(style))
        {
            var colon = part.IndexOf(':');
            if (colon <= 0) continue;
            map[part[..colon].Trim()] = part[(colon + 1)..].Trim();
        }

        return map;
    }

    /// <summary>Splits declarations on semicolons outside quotes (font names may be quoted).</summary>
    private static IEnumerable<string> SplitCss(string style)
    {
        var start = 0;
        char quote = '\0';
        for (var i = 0; i < style.Length; i++)
        {
            var c = style[i];
            if (quote != '\0') { if (c == quote) quote = '\0'; }
            else if (c is '"' or '\'') quote = c;
            else if (c == ';') { yield return style[start..i]; start = i + 1; }
        }

        if (start < style.Length) yield return style[start..];
    }

    private static double? Px(string? value) =>
        value is not null && value.EndsWith("px", StringComparison.Ordinal)
        && double.TryParse(value[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var px) ? px : null;

    private static int? Int(string? value) => int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : null;

    private static bool HasAny(IElement e, string[] classes) => classes.Any(e.ClassList.Contains);

    /// <summary>Non-breaking spaces and zero-width characters become ordinary text.</summary>
    private static string Clean(string text) => text.Replace('\u00A0', ' ').Replace("\u200B", "").Replace("\uFEFF", "");
}
