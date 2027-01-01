using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;

namespace SharePointMaster.Core.Documents;

/// <param name="InferHeadings">Make headings of short paragraphs in large text that use no heading style.</param>
public sealed record MarkdownOptions(bool Images = true, bool Comments = true, string ImageFolder = "images", bool InferHeadings = false);

/// <summary>An image to save next to the Markdown, under its relative path.</summary>
public sealed record ImageFile(string RelativePath, byte[] Data);

public sealed record MarkdownStats(
    int Headings,
    int Paragraphs,
    int ListItems,
    int Tables,
    int Images,
    int ImagesMissing,
    int Links,
    int Footnotes,
    int Endnotes,
    int Comments,
    int ResolvedComments,
    int CommentMarkers,
    int CommentStarts = 0);

public sealed record MarkdownResult(string Markdown, IReadOnlyList<ImageFile> Images, MarkdownStats Stats);

/// <summary>
/// Writes a <see cref="DocumentModel"/> as Markdown that Obsidian, GitHub and VS Code all read:
/// standard links, pictures as relative links into an image folder, footnotes for notes and comments.
/// </summary>
public static partial class MarkdownWriter
{
    [GeneratedRegex(@"^(\s*)(#|>|[-+*] |\d+[.)](\s|$))")]
    private static partial Regex LineStartMarkup();

    public static MarkdownResult Write(DocumentModel model, DocumentCapture capture, MarkdownOptions? options = null)
    {
        var writer = new Writer(capture, options ?? new MarkdownOptions());
        return writer.Run(model);
    }

    private sealed class Level
    {
        public required double Indent;
        public required int Offset;
        public int? Number;
        public bool Letter;
    }

    private sealed class Writer(DocumentCapture capture, MarkdownOptions options)
    {
        private readonly List<ImageFile> _images = [];
        private readonly Dictionary<(int Page, int Index), string> _rendered =
            capture.Rendered.ToDictionary(r => (r.Page, r.Index), r => r.DataUrl);
        private readonly List<NoteRef> _footnoteRefs = [];
        private readonly List<NoteRef> _endnoteRefs = [];
        private int _headings, _paragraphs, _listItems, _tables, _missing, _links, _commentMarkers, _commentStarts;
        private readonly HashSet<int> _commentsMarked = [];

        public MarkdownResult Run(DocumentModel model)
        {
            var chunks = new List<string>();
            var blocks = Layout.Flatten(model.Blocks);
            WriteBlocks(options.InferHeadings ? InferHeadings(blocks) : blocks, chunks);
            var body = string.Join("\n\n", chunks.Where(c => c.Length > 0));

            var tail = new List<string>();
            var notes = WriteNotes();
            if (notes.Length > 0) tail.Add(notes);
            var comments = WriteComments();
            if (comments.Length > 0) tail.Add(comments);

            var text = string.Join("\n\n", new[] { body }.Concat(tail).Where(t => t.Length > 0));
            if (text.Length > 0) text += "\n";

            var stats = new MarkdownStats(_headings, _paragraphs, _listItems, _tables, _images.Count, _missing, _links,
                capture.Footnotes.Count, capture.Endnotes.Count, options.Comments ? capture.Comments.Count : 0,
                options.Comments ? capture.Comments.Count(c => c.Resolved) : 0, _commentMarkers, _commentStarts);
            return new MarkdownResult(text, _images, stats);
        }

        // ---- headings shown by size ---------------------------------------------------------

        /// <summary>
        /// Many documents make titles with large text in the Normal style instead of a heading style.
        /// A short paragraph on its own, in text clearly larger than the body text (at least 16 pt, or
        /// 14 pt and bold), becomes a heading; larger sizes get higher levels.
        /// </summary>
        private static IReadOnlyList<Block> InferHeadings(IReadOnlyList<Block> blocks)
        {
            var normal = blocks.OfType<Paragraph>().Where(p => p.Kind == ParagraphKind.Normal && p.FontSize > 0 && !p.IsEmpty).ToList();
            if (normal.Count == 0) return blocks;
            var body = normal.GroupBy(p => Math.Round(p.FontSize))
                .OrderByDescending(g => g.Sum(p => Plain(p.Inlines).Length)).First().Key;

            bool Candidate(Paragraph p)
            {
                if (p.Kind != ParagraphKind.Normal || p.List is not null || p.IsEmpty || p.FontSize < body + 2) return false;
                if (p.Inlines.Any(i => i is LineBreak or Picture or NoteRef)) return false;
                var text = Plain(p.Inlines).Trim();
                if (text.Length is 0 or > 120) return false;
                var bold = p.Inlines.OfType<TextRun>().Where(r => r.Text.Trim().Length > 0).All(r => r.Style.HasFlag(TextStyle.Bold));
                return p.FontSize >= 16 || (p.FontSize >= 14 && bold);
            }

            var sizes = blocks.OfType<Paragraph>().Where(Candidate).Select(p => Math.Round(p.FontSize)).Distinct().OrderDescending().ToList();
            if (sizes.Count == 0) return blocks;
            var top = blocks.OfType<Paragraph>().Any(p => p.Kind == ParagraphKind.Title || p is { Kind: ParagraphKind.Heading, Level: 1 }) ? 2 : 1;
            return blocks.Select(b => b is Paragraph p && Candidate(p)
                ? p with { Kind = ParagraphKind.Heading, Level = Math.Min(6, top + sizes.IndexOf(Math.Round(p.FontSize))) }
                : b).ToList();
        }

        // ---- blocks -----------------------------------------------------------------------

        private void WriteBlocks(IReadOnlyList<Block> blocks, List<string> chunks)
        {
            var levels = new List<Level>();
            var listLines = new StringBuilder();

            void EndList()
            {
                if (listLines.Length > 0) chunks.Add(listLines.ToString().TrimEnd('\n'));
                listLines.Clear();
                levels.Clear();
            }

            for (var i = 0; i < blocks.Count; i++)
            {
                var block = blocks[i];
                if (block is Paragraph { List: { } list } item)
                {
                    WriteListItem(item, list, levels, listLines);
                    continue;
                }

                if (block is Paragraph continuation && levels.Count > 0 && continuation.Kind == ParagraphKind.Normal
                    && !continuation.IsEmpty && levels.FindLastIndex(l => Math.Abs(l.Indent - continuation.Indent) <= 2) is var at and >= 0)
                {
                    var pad = new string(' ', levels[at].Offset);
                    listLines.Append('\n').Append(pad).Append(Inlines(continuation.Inlines, TextStyle.None)).Append('\n');
                    _paragraphs++;
                    continue;
                }

                if (block is Paragraph { IsEmpty: true, RuleAfter: false }) continue;
                EndList();

                switch (block)
                {
                    case Paragraph { Kind: ParagraphKind.Code }:
                    {
                        var lines = new List<string>();
                        while (i < blocks.Count && blocks[i] is Paragraph { Kind: ParagraphKind.Code } code)
                        {
                            lines.Add(Plain(code.Inlines));
                            i++;
                        }

                        i--;
                        chunks.Add("```\n" + string.Join("\n", lines) + "\n```");
                        break;
                    }

                    case Paragraph { Kind: ParagraphKind.TocEntry }:
                    {
                        var lines = new List<string>();
                        var top = int.MaxValue;
                        var start = i;
                        for (var j = i; j < blocks.Count && blocks[j] is Paragraph { Kind: ParagraphKind.TocEntry } e; j++) top = Math.Min(top, e.Level);
                        while (i < blocks.Count && blocks[i] is Paragraph { Kind: ParagraphKind.TocEntry } entry)
                        {
                            var text = TocText(entry.Inlines);
                            if (text.Length > 0) lines.Add(new string(' ', 2 * Math.Max(0, entry.Level - top)) + "- " + text);
                            i++;
                        }

                        i--;
                        if (lines.Count > 0) chunks.Add(string.Join("\n", lines));
                        break;
                    }

                    case Paragraph paragraph:
                        chunks.Add(WriteParagraph(paragraph));
                        break;

                    case Table table:
                        var written = WriteTable(table);
                        if (written.Length == 0) break;
                        chunks.Add(written);
                        _tables++;
                        break;

                    case Rule:
                        chunks.Add("---");
                        break;
                }
            }

            EndList();
        }

        private string WriteParagraph(Paragraph p)
        {
            string text;
            switch (p.Kind)
            {
                case ParagraphKind.Heading:
                    _headings++;
                    text = new string('#', Math.Clamp(p.Level, 1, 6)) + " " + Inlines(p.Inlines, TextStyle.Bold | TextStyle.Italic | TextStyle.Underline).Trim();
                    break;
                case ParagraphKind.Title:
                    _headings++;
                    text = "# " + Inlines(p.Inlines, TextStyle.Bold | TextStyle.Italic | TextStyle.Underline).Trim();
                    break;
                case ParagraphKind.Subtitle:
                    text = Emphasis(Inlines(p.Inlines, TextStyle.Bold | TextStyle.Italic).Trim(), "*");
                    break;
                case ParagraphKind.Quote:
                    _paragraphs++;
                    text = "> " + Inlines(p.Inlines, TextStyle.Italic).Trim();
                    break;
                case ParagraphKind.Caption:
                    _paragraphs++;
                    text = EscapeLineStart(Inlines(p.Inlines, TextStyle.Italic).Trim());
                    break;
                default:
                    if (!p.IsEmpty) _paragraphs++;
                    text = EscapeLineStart(Inlines(p.Inlines, TextStyle.None).Trim());
                    break;
            }

            if (p.RuleAfter) text = text.Length == 0 ? "---" : text + "\n\n---";
            return text;
        }

        private void WriteListItem(Paragraph item, ListInfo list, List<Level> levels, StringBuilder lines)
        {
            while (levels.Count > 0 && list.Indent < levels[^1].Indent - 2) levels.RemoveAt(levels.Count - 1);
            if (levels.Count == 0 || list.Indent > levels[^1].Indent + 2)
            {
                var offset = levels.Count == 0 ? 0 : levels[^1].Offset;
                levels.Add(new Level { Indent = list.Indent, Offset = offset });
            }

            var level = levels[^1];
            var parentOffset = levels.Count > 1 ? levels[^2].Offset : 0;
            var number = ListMarkers.Number(list.Marker, level.Number, level.Letter);
            string prefix;
            if (number is { } n)
            {
                prefix = n.ToString(CultureInfo.InvariantCulture) + ". ";
                level.Letter = ListMarkers.IsLetter(list.Marker, n);
                level.Number = n;
            }
            else
            {
                prefix = "- ";
                level.Number = null;
            }

            level.Offset = parentOffset + prefix.Length;
            _listItems++;
            lines.Append(new string(' ', parentOffset)).Append(prefix)
                .Append(EscapeLineStart(Inlines(item.Inlines, TextStyle.None).Trim())).Append('\n');
        }

        private string WriteTable(Table table)
        {
            var grid = Grid(table, cell => CellText(cell.Blocks));
            if (grid.Count == 0) return "";
            var columns = grid.Max(r => r.Count);
            var sb = new StringBuilder();
            for (var r = 0; r < grid.Count; r++)
            {
                var row = grid[r];
                sb.Append('|');
                for (var c = 0; c < columns; c++) sb.Append(' ').Append(c < row.Count ? row[c] : "").Append(" |");
                sb.Append('\n');
                if (r == 0)
                {
                    sb.Append('|');
                    for (var c = 0; c < columns; c++) sb.Append(" --- |");
                    sb.Append('\n');
                }
            }

            return sb.ToString().TrimEnd('\n');
        }

        /// <summary>
        /// Lays the cells out on a grid: a merged cell keeps its text in its first position and
        /// leaves the positions it covers empty.
        /// </summary>
        private static List<List<string>> Grid(Table table, Func<TableCell, string> text)
        {
            var grid = new List<List<string>>();
            var covered = new Dictionary<(int, int), bool>();
            for (var r = 0; r < table.Rows.Count; r++)
            {
                var row = new List<string>();
                var c = 0;
                foreach (var cell in table.Rows[r].Cells)
                {
                    while (covered.ContainsKey((r, c))) { row.Add(""); c++; }
                    row.Add(text(cell));
                    for (var extra = 1; extra < cell.ColSpan; extra++) row.Add("");
                    for (var down = 1; down < cell.RowSpan; down++)
                        for (var across = 0; across < cell.ColSpan; across++)
                            covered[(r + down, c + across)] = true;
                    c += cell.ColSpan;
                }

                while (covered.ContainsKey((r, c))) { row.Add(""); c++; }
                grid.Add(row);
            }

            // Word's column spans can add up to more columns than the table shows: a column empty
            // in every row is dropped.
            var width = grid.Count == 0 ? 0 : grid.Max(r => r.Count);
            var keep = Enumerable.Range(0, width).Where(c => grid.Any(r => c < r.Count && r[c].Trim().Length > 0)).ToList();
            if (keep.Count == 0) return [];
            return grid.Select(r => keep.Select(c => c < r.Count ? r[c] : "").ToList()).ToList();
        }

        private string CellText(IReadOnlyList<Block> blocks)
        {
            var parts = new List<string>();
            // A list in a cell keeps Word's markers ("1)", "a.") and shows its levels by indenting:
            // Markdown lists cannot be used inside a table cell.
            var indents = blocks.OfType<Paragraph>().Where(p => p.List is not null).Select(p => Math.Round(p.List!.Indent / 4))
                .Distinct().Order().ToList();
            foreach (var block in blocks)
            {
                switch (block)
                {
                    case Paragraph { IsEmpty: true }:
                        break;
                    case Paragraph { List: { } list } item:
                        _listItems++;
                        var depth = indents.IndexOf(Math.Round(list.Indent / 4));
                        var marker = ListMarkers.Number(list.Marker) is null ? "-" : Escape(list.Marker, true);
                        parts.Add(string.Concat(Enumerable.Repeat("&nbsp;&nbsp;&nbsp;&nbsp;", Math.Max(0, depth))) + marker + " "
                                  + Inlines(item.Inlines, TextStyle.None, table: true).Trim());
                        break;
                    case Paragraph paragraph:
                        if (paragraph.Kind != ParagraphKind.Code) _paragraphs++;
                        parts.Add(paragraph.Kind == ParagraphKind.Code
                            ? "`" + Plain(paragraph.Inlines).Replace("|", "\\|") + "`"
                            : Inlines(paragraph.Inlines, paragraph.Kind is ParagraphKind.Heading or ParagraphKind.Title
                                ? TextStyle.Bold | TextStyle.Italic : TextStyle.None, table: true).Trim());
                        break;
                    case Table nested:
                        // A small table in a cell: one line per row, its cells separated by " / ".
                        // Empty cells and rows are left out, and an empty table writes nothing.
                        var rows = Grid(nested, cell => CellText(cell.Blocks).Replace("<br>", " ").Trim())
                            .Select(r => string.Join(" / ", r.Where(c => c.Length > 0))).Where(r => r.Length > 0).ToList();
                        if (rows.Count == 0) break;
                        _tables++;
                        parts.Add(string.Join("<br>", rows));
                        break;
                }
            }

            return string.Join("<br>", parts);
        }

        // ---- inlines ----------------------------------------------------------------------

        /// <param name="drop">Formatting the paragraph style already implies (italic in a quote).</param>
        private string Inlines(IReadOnlyList<Inline> inlines, TextStyle drop, bool table = false)
        {
            var sb = new StringBuilder();
            foreach (var inline in Tidy(inlines))
            {
                switch (inline)
                {
                    case TextRun run:
                        sb.Append(Run(run.Text, run.Style & ~drop, table));
                        break;
                    case LineBreak:
                        sb.Append("<br>");
                        break;
                    case Link link:
                        sb.Append(WriteLink(link, drop, table));
                        break;
                    case Picture picture:
                        sb.Append(WritePicture(picture));
                        break;
                    case NoteRef note:
                        (note.Kind == NoteKind.Footnote ? _footnoteRefs : _endnoteRefs).Add(note);
                        sb.Append("[^").Append(NoteLabel(note)).Append(']');
                        break;
                    case CommentRef comment:
                        _commentStarts = Math.Max(_commentStarts, comment.Number);
                        if (options.Comments && comment.Number <= capture.Comments.Count && _commentsMarked.Add(comment.Number))
                        {
                            _commentMarkers++;
                            sb.Append("[^c").Append(comment.Number.ToString(CultureInfo.InvariantCulture)).Append(']');
                        }

                        break;
                }
            }

            return sb.ToString();
        }

        private const TextStyle EmphasisStyles = TextStyle.Bold | TextStyle.Italic | TextStyle.Underline | TextStyle.Strike;

        /// <summary>
        /// Word splits runs at spell-check and revision boundaries, so formatting can stop in the middle
        /// of a word or at the space between two bold words. A space between two runs of the same
        /// formatting takes that formatting, and emphasis that stops inside a word is widened to the
        /// whole word: "**Go** **here**" becomes "**Go here**", "**strateg**y" becomes "**strategy**".
        /// </summary>
        internal static List<Inline> Tidy(IReadOnlyList<Inline> inlines)
        {
            var list = inlines.ToList();
            for (var i = 1; i + 1 < list.Count; i++)
            {
                if (list[i] is TextRun { Text: var space } gap && space.Length > 0 && space.Trim().Length == 0
                    && list[i - 1] is TextRun before && list[i + 1] is TextRun after
                    && before.Style == after.Style && (before.Style & EmphasisStyles) != 0 && gap.Style == (before.Style & ~EmphasisStyles))
                {
                    list[i] = gap with { Style = before.Style };
                }
            }

            list = Merge(list);
            for (var i = 0; i < list.Count; i++)
            {
                if (list[i] is not TextRun run || (run.Style & EmphasisStyles) == 0 || run.Text.Trim().Length == 0) continue;
                var plain = run.Style & ~EmphasisStyles;
                if (i + 1 < list.Count && list[i + 1] is TextRun next && next.Style == plain
                    && run.Text.Length > 0 && char.IsLetterOrDigit(run.Text[^1]) && next.Text.Length > 0 && char.IsLetterOrDigit(next.Text[0]))
                {
                    var n = next.Text.TakeWhile(char.IsLetterOrDigit).Count();
                    list[i] = run = run with { Text = run.Text + next.Text[..n] };
                    list[i + 1] = next with { Text = next.Text[n..] };
                }

                if (i > 0 && list[i - 1] is TextRun previous && previous.Style == plain
                    && run.Text.Length > 0 && char.IsLetterOrDigit(run.Text[0]) && previous.Text.Length > 0 && char.IsLetterOrDigit(previous.Text[^1]))
                {
                    var n = previous.Text.Reverse().TakeWhile(char.IsLetterOrDigit).Count();
                    list[i] = run with { Text = previous.Text[^n..] + run.Text };
                    list[i - 1] = previous with { Text = previous.Text[..^n] };
                }
            }

            return Merge(list.Where(i => i is not TextRun { Text.Length: 0 }).ToList());

            static List<Inline> Merge(List<Inline> items)
            {
                var merged = new List<Inline>();
                foreach (var item in items)
                {
                    if (item is TextRun run && merged.Count > 0 && merged[^1] is TextRun last && last.Style == run.Style)
                        merged[^1] = last with { Text = last.Text + run.Text };
                    else
                        merged.Add(item);
                }

                return merged;
            }
        }

        private static string NoteLabel(NoteRef note) =>
            note.Mark.Length > 0 && note.Mark.All(char.IsLetterOrDigit) ? note.Mark : note.Number.ToString(CultureInfo.InvariantCulture);

        private string WriteLink(Link link, TextStyle drop, bool table)
        {
            var text = Inlines(link.Inlines, drop, table);
            var plain = Plain(link.Inlines).Trim();
            if (link.Href.StartsWith('#') || link.Href.Length == 0 || link.Href.StartsWith("bookmark:", StringComparison.OrdinalIgnoreCase)) return text;
            _links++;
            if (plain == link.Href || plain + "/" == link.Href || "mailto:" + plain == link.Href) return "<" + link.Href + ">";
            return "[" + text.Trim() + "](" + link.Href.Replace(" ", "%20").Replace("(", "%28").Replace(")", "%29") + ")";
        }

        private string WritePicture(Picture picture)
        {
            var alt = (picture.Alt ?? "").Replace("|", " ").Replace("[", "").Replace("]", "");
            alt = Regex.Replace(alt, @"\s{2,}", " ").Trim();
            if (!options.Images) return "![" + alt + "]()";

            var data = _rendered.GetValueOrDefault((picture.Page, picture.IndexOnPage)) ?? picture.DataUrl;
            if (DataUrl(data) is not { } decoded)
            {
                _missing++;
                return "![" + alt + "]()";
            }

            var name = $"image-{_images.Count + 1:00}.{decoded.Extension}";
            var path = options.ImageFolder + "/" + name;
            _images.Add(new ImageFile(path, decoded.Bytes));
            return "![" + alt + "](" + path + ")";
        }

        private static (byte[] Bytes, string Extension)? DataUrl(string? url)
        {
            if (url is null || !url.StartsWith("data:", StringComparison.Ordinal)) return null;
            var comma = url.IndexOf(',');
            if (comma < 0) return null;
            var header = url[5..comma];
            if (!header.EndsWith(";base64", StringComparison.Ordinal)) return null;
            var mime = header[..^7].ToLowerInvariant();
            var extension = mime switch
            {
                "image/jpeg" or "image/jpg" => "jpg",
                "image/png" => "png",
                "image/gif" => "gif",
                "image/svg+xml" => "svg",
                "image/webp" => "webp",
                "image/bmp" => "bmp",
                _ => null,
            };
            if (extension is null) return null;
            try
            {
                return (Convert.FromBase64String(url[(comma + 1)..]), extension);
            }
            catch (FormatException)
            {
                return null;
            }
        }

        // ---- notes and comments -----------------------------------------------------------

        private string WriteNotes()
        {
            var lines = new List<string>();
            AddNotes(capture.Footnotes, _footnoteRefs, lines);
            AddNotes(capture.Endnotes, _endnoteRefs, lines);
            return string.Join("\n", lines);
        }

        private void AddNotes(IReadOnlyList<CapturedNote> notes, List<NoteRef> refs, List<string> lines)
        {
            for (var i = 0; i < notes.Count; i++)
            {
                var label = i < refs.Count ? NoteLabel(refs[i]) : (notes[i].Mark.Length > 0 ? notes[i].Mark : (i + 1).ToString(CultureInfo.InvariantCulture));
                var paragraphs = WordHtmlParser.ParseNote(notes[i].Html).OfType<Paragraph>().Where(p => !p.IsEmpty)
                    .Select(p => Inlines(p.Inlines, TextStyle.None).Trim()).ToList();
                lines.Add($"[^{label}]: " + string.Join("\n    ", paragraphs));
            }
        }

        private string WriteComments()
        {
            if (!options.Comments || capture.Comments.Count == 0) return "";
            var sb = new StringBuilder("## Comments\n\n");
            for (var i = 0; i < capture.Comments.Count; i++)
            {
                var thread = capture.Comments[i];
                if (thread.Posts.Count == 0) continue;
                sb.Append("[^c").Append(i + 1).Append("]: ");
                if (thread.Resolved) sb.Append("*(resolved)* ");
                sb.Append(Post(thread.Posts[0])).Append('\n');
                foreach (var reply in thread.Posts.Skip(1)) sb.Append("    - ").Append(Post(reply)).Append('\n');
            }

            return sb.ToString().TrimEnd('\n');
        }

        private static string Post(CapturedPost post) =>
            $"**{Escape(post.Author, false)}**, {CommentDates.Normalize(post.When)}: {CommentHtml(post.Html)}";

        private static readonly HtmlParser Html = new();

        /// <summary>A comment's HTML as one line of Markdown: links kept, paragraphs and breaks as &lt;br&gt;.</summary>
        internal static string CommentHtml(string html)
        {
            var document = Html.ParseDocument("<html><body>" + html + "</body></html>");
            var sb = new StringBuilder();
            void Walk(INode node)
            {
                foreach (var child in node.ChildNodes)
                {
                    switch (child)
                    {
                        case IText text:
                            sb.Append(Escape(text.Data.Replace('\u00A0', ' ').Replace("\u200B", ""), false));
                            break;
                        case IElement { LocalName: "br" }:
                            sb.Append("<br>");
                            break;
                        case IElement { LocalName: "a" } a when a.GetAttribute("href") is { } href && !a.TextContent.TrimStart().StartsWith('@')
                                                                && !href.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase):
                            sb.Append('[').Append(Escape(a.TextContent, false)).Append("](").Append(href.Replace(" ", "%20")).Append(')');
                            break;
                        case IElement { LocalName: "p" or "div" } block:
                            if (sb.Length > 0 && !sb.ToString().EndsWith("<br>", StringComparison.Ordinal)) sb.Append("<br>");
                            Walk(block);
                            break;
                        case IElement { LocalName: "strong" or "b" } bold:
                            sb.Append("**").Append(CommentHtml(bold.InnerHtml)).Append("**");
                            break;
                        case IElement { LocalName: "em" or "i" } italic:
                            sb.Append('*').Append(CommentHtml(italic.InnerHtml)).Append('*');
                            break;
                        case IElement { LocalName: "svg" or "style" or "script" or "button" }:
                            break;
                        case IElement element:
                            Walk(element);
                            break;
                    }
                }
            }

            Walk(document.Body!);
            var result = sb.ToString().Trim();
            while (result.EndsWith("<br>", StringComparison.Ordinal)) result = result[..^4].TrimEnd();
            while (result.StartsWith("<br>", StringComparison.Ordinal)) result = result[4..].TrimStart();
            return result;
        }

        // ---- text -------------------------------------------------------------------------

        private static string Run(string text, TextStyle style, bool table)
        {
            if (text.Length == 0) return "";
            if (style.HasFlag(TextStyle.Code))
            {
                var code = text.Trim();
                if (code.Length == 0) return text;
                var fence = code.Contains('`') ? "``" : "`";
                var body = fence + (fence.Length > 1 ? " " + code + " " : code) + fence;
                if (table) body = body.Replace("|", "\\|");
                return Lead(text) + body + Trail(text);
            }

            var escaped = Escape(text, table);
            var inner = escaped.Trim();
            if (inner.Length == 0) return escaped;
            var lead = Lead(escaped);
            var trail = Trail(escaped);

            if (style.HasFlag(TextStyle.Superscript)) inner = "<sup>" + inner + "</sup>";
            if (style.HasFlag(TextStyle.Subscript)) inner = "<sub>" + inner + "</sub>";
            if (style.HasFlag(TextStyle.Underline)) inner = "<u>" + inner + "</u>";
            if (style.HasFlag(TextStyle.Strike)) inner = "~~" + inner + "~~";
            var bold = style.HasFlag(TextStyle.Bold);
            var italic = style.HasFlag(TextStyle.Italic);
            if (bold && italic) inner = "***" + inner + "***";
            else if (bold) inner = "**" + inner + "**";
            else if (italic) inner = "*" + inner + "*";
            return lead + inner + trail;
        }

        private static string Lead(string s) => s[..(s.Length - s.TrimStart().Length)];

        private static string Trail(string s) => s[s.TrimEnd().Length..];

        private static string Emphasis(string text, string marker) => text.Length == 0 ? "" : marker + text + marker;

        internal static string Escape(string text, bool table)
        {
            var sb = new StringBuilder(text.Length + 8);
            foreach (var c in text)
            {
                switch (c)
                {
                    case '\\' or '*' or '_' or '`' or '[' or ']' or '<':
                        sb.Append('\\').Append(c);
                        break;
                    case '|' when table:
                        sb.Append("\\|");
                        break;
                    case '\t':
                        sb.Append(' ');
                        break;
                    default:
                        sb.Append(c);
                        break;
                }
            }

            return sb.ToString();
        }

        /// <summary>Text that would read as a heading, quote or list at the start of a line is escaped.</summary>
        private static string EscapeLineStart(string text)
        {
            var match = LineStartMarkup().Match(text);
            if (!match.Success) return text;
            var at = match.Groups[2].Index;
            var token = match.Groups[2].Value;
            if (char.IsDigit(token[0]))
            {
                var dot = token.IndexOfAny(['.', ')']);
                return text[..(at + dot)] + "\\" + text[(at + dot)..];
            }

            return text[..at] + "\\" + text[at..];
        }

        private static string Plain(IReadOnlyList<Inline> inlines)
        {
            var sb = new StringBuilder();
            foreach (var inline in inlines)
            {
                switch (inline)
                {
                    case TextRun run: sb.Append(run.Text); break;
                    case Link link: sb.Append(Plain(link.Inlines)); break;
                    case LineBreak: sb.Append('\n'); break;
                }
            }

            return sb.ToString();
        }

        /// <summary>A table-of-contents entry without its page number: the text before the tab.</summary>
        private string TocText(IReadOnlyList<Inline> inlines)
        {
            var before = new List<Inline>();
            foreach (var inline in inlines)
            {
                if (inline is TextRun { Text: var t } && t.Contains('\t'))
                {
                    before.Add(new TextRun(t[..t.IndexOf('\t')]));
                    break;
                }

                if (inline is Link link && Plain(link.Inlines).Contains('\t'))
                {
                    before.Add(new TextRun(Plain(link.Inlines).Split('\t')[0]));
                    break;
                }

                before.Add(inline is Link l ? new TextRun(Plain(l.Inlines)) : inline);
            }

            return Inlines(before, TextStyle.Bold | TextStyle.Italic | TextStyle.Underline).Trim();
        }
    }
}
