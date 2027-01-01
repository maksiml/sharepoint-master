using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;

namespace SharePointMaster.Core.Documents;

public sealed record MarkdownOptions(bool Images = true, bool Comments = true, string ImageFolder = "images");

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
            WriteBlocks(model.Blocks, chunks);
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
                        chunks.Add(WriteTable(table));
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

            return grid;
        }

        private string CellText(IReadOnlyList<Block> blocks)
        {
            var parts = new List<string>();
            int? number = null;
            foreach (var block in blocks)
            {
                switch (block)
                {
                    case Paragraph { IsEmpty: true }:
                        break;
                    case Paragraph { List: { } list } item:
                        number = ListMarkers.Number(list.Marker, number);
                        _listItems++;
                        parts.Add((number is { } n ? n.ToString(CultureInfo.InvariantCulture) + ". " : "- ")
                                  + Inlines(item.Inlines, TextStyle.None, table: true).Trim());
                        break;
                    case Paragraph paragraph:
                        number = null;
                        if (paragraph.Kind != ParagraphKind.Code) _paragraphs++;
                        parts.Add(paragraph.Kind == ParagraphKind.Code
                            ? "`" + Plain(paragraph.Inlines).Replace("|", "\\|") + "`"
                            : Inlines(paragraph.Inlines, paragraph.Kind is ParagraphKind.Heading or ParagraphKind.Title
                                ? TextStyle.Bold | TextStyle.Italic : TextStyle.None, table: true).Trim());
                        break;
                    case Table nested:
                        _tables++;
                        var rows = Grid(nested, cell => CellText(cell.Blocks).Replace("<br>", " "));
                        parts.Add(string.Join("<br>", rows.Select(r => string.Join(" / ", r))));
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
            foreach (var inline in inlines)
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
