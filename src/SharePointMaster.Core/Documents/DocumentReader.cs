using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Playwright;
using SharePointMaster.Core.Browser;

namespace SharePointMaster.Core.Documents;

public sealed record DocumentOptions(string Url, TimeSpan Timeout, bool Comments = true, Action<string>? Log = null);

/// <summary>
/// Opens a Word document in Word for the web and records what it shows: every page, scrolled into
/// view in turn (Word only fills in pages near the screen), the footnotes and endnotes from the note
/// panel, and the comment threads from the comments pane. Nothing is downloaded: the document is
/// read from the page the signed-in account is shown.
/// </summary>
public static partial class DocumentReader
{
    /// <summary>A tall window lets Word fill in several pages at once, so fewer scroll steps are needed.</summary>
    private const int ViewportWidth = 1400;

    private const int ViewportHeight = 2400;

    /// <summary>How long Word gets to fill in the pages after each scroll step before they are checked.</summary>
    private static readonly TimeSpan SettleTime = TimeSpan.FromMilliseconds(600);

    /// <summary>Between checks of whether the pages on screen are filled in.</summary>
    private static readonly TimeSpan FillPoll = TimeSpan.FromMilliseconds(300);

    /// <summary>The longest wait for the pages on screen to be filled in after a scroll step.</summary>
    private static readonly TimeSpan MaxFillWait = TimeSpan.FromSeconds(5);

    private static readonly TimeSpan FrameWait = TimeSpan.FromSeconds(60);

    [GeneratedRegex(@"^Page (\d+)$")]
    private static partial Regex PageLabel();

    [GeneratedRegex(@"^(?:Read-only |Resolved )?(?:comment|reply) from (?<author>.+?) on (?<when>.+?\d{1,2}:\d{2}\s?[AP]M|[^,]+, \d{4}|[^,]+), (?<text>[\s\S]*)$", RegexOptions.IgnoreCase)]
    private static partial Regex PostLabel();

    public static async Task<DocumentCapture> ReadAsync(IPage page, DocumentOptions options, CancellationToken ct = default)
    {
        var log = options.Log ?? (_ => { });
        var deadline = DateTime.UtcNow + options.Timeout;
        await page.SetViewportSizeAsync(ViewportWidth, ViewportHeight);
        await Navigation.GoToAsync(page, options.Url, deadline, log, ct);

        var frame = await WaitForWordAsync(page, deadline, log, ct);
        var title = Title(await page.TitleAsync());
        log($"doc: Word for the web loaded \"{title}\"");

        // Word marks commented text in the page only once it has loaded the comments, and a page
        // read before that shows open comments like resolved ones. Opening the pane loads them.
        if (options.Comments) await OpenCommentsAsync(frame, log, ct);

        var (pages, rendered, status) = await ReadPagesAsync(frame, deadline, log, ct);
        log($"doc: read {pages.Count} pages ({status.Words?.ToString() ?? "?"} words, mode {status.Mode ?? "?"})");

        var footnotes = await ReadNotesAsync(frame, pages, "Footnote", deadline, log, ct);
        var endnotes = await ReadNotesAsync(frame, pages, "Endnote", deadline, log, ct);

        // The threads are read last: straight after load the pane can list only part of them.
        IReadOnlyList<CapturedThread> comments = [];
        if (options.Comments)
        {
            comments = await ReadCommentsAsync(frame, page, deadline, log, ct);
        }
        return new DocumentCapture
        {
            Url = options.Url,
            Title = title,
            Mode = status.Mode,
            PageCount = status.Pages,
            WordCount = status.Words,
            Pages = pages.Select(p => p.Html).ToList(),
            Rendered = rendered,
            Footnotes = footnotes,
            Endnotes = endnotes,
            Comments = comments,
            CommentsRead = options.Comments,
        };
    }

    /// <summary>The document's name from the browser tab: "Report.docx" or "Report.docx - Word".</summary>
    internal static string? Title(string? tab)
    {
        if (string.IsNullOrWhiteSpace(tab)) return null;
        // The separator is a hyphen, an en dash, an em dash or a bar.
        var name = Regex.Replace(tab.Trim(), "\\s+[-\u2013\u2014|]\\s+(Microsoft\\s+)?Word(\\s+Online|\\s+for the web)?$", "", RegexOptions.IgnoreCase);
        name = Regex.Replace(name, @"\.(docx|docm|doc|dotx|odt|rtf)$", "", RegexOptions.IgnoreCase).Trim();
        return name.Length == 0 ? null : name;
    }

    private static async Task<IFrame> WaitForWordAsync(IPage page, DateTime deadline, Action<string> log, CancellationToken ct)
    {
        var until = Min(deadline, DateTime.UtcNow + FrameWait);
        while (DateTime.UtcNow < until)
        {
            ct.ThrowIfCancellationRequested();
            var frame = page.Frames.FirstOrDefault(f => f.Name.StartsWith("WacFrame_", StringComparison.Ordinal));
            if (frame is not null)
            {
                if (frame.Url.Contains("wordviewerframe", StringComparison.OrdinalIgnoreCase))
                {
                    throw new SpmException(ExitCode.Error,
                        "The document opens in Word's read-only viewer (usually an old .doc file), which shows pages as pictures "
                        + "without text. Only documents Word for the web opens for viewing or editing (.docx) can be read.");
                }

                if (!frame.Name.StartsWith("WacFrame_Word", StringComparison.Ordinal))
                {
                    throw new SpmException(ExitCode.Error, $"The address opens {frame.Name["WacFrame_".Length..].Split('_')[0]}, not a Word document.");
                }

                try
                {
                    if (await frame.Locator("#PagesContainer .Page").CountAsync() > 0) return frame;
                }
                catch (PlaywrightException)
                {
                    // The frame is still loading.
                }
            }

            await Task.Delay(500, ct);
        }

        throw new SpmException(ExitCode.Timeout, "Word for the web did not show the document in time.");
    }

    private sealed record PageHtml(int Number, string Html);

    internal sealed record StatusInfo(int? Pages, int? Words, string? Mode);

    private sealed record PageCopy(string Html, PageFill Fill);

    private static async Task<(List<PageHtml> Pages, List<RenderedImage> Rendered, StatusInfo Status)> ReadPagesAsync(
        IFrame frame, DateTime deadline, Action<string> log, CancellationToken ct)
    {
        var seen = new Dictionary<int, PageCopy>();
        var rendered = new Dictionary<(int, int), string>();
        await frame.EvaluateAsync("() => { const v = document.querySelector('#WACViewPanel'); if (v) v.scrollTop = 0; }");
        await WaitForFillAsync(frame, ct);

        double lastTop = -1;
        var still = 0;
        var step = 0;
        var revisited = false;
        JsonElement status = default;
        while (true)
        {
            if (DateTime.UtcNow > deadline)
            {
                throw new SpmException(ExitCode.Timeout, $"Gave up after reading {seen.Count} pages; Word for the web was still laying out the document. Try a longer --timeout.");
            }

            ct.ThrowIfCancellationRequested();
            await CollectAsync(frame, seen, rendered);
            status = await frame.EvaluateAsync<JsonElement>(DocumentScripts.Status);
            var total = Int(status, "pages");
            if (++step % 10 == 0) log($"doc: {seen.Count} of {total?.ToString() ?? "?"} pages read");

            var top = await frame.EvaluateAsync<double>(DocumentScripts.Scroll, 0.9);
            still = Math.Abs(top - lastTop) < 1 ? still + 1 : 0;
            lastTop = top;
            await WaitForFillAsync(frame, ct);

            // At the end, Word may still be laying out pages (the count grows), or have skipped some,
            // or left some only partly filled.
            if (still >= 3)
            {
                await CollectAsync(frame, seen, rendered);
                status = await frame.EvaluateAsync<JsonElement>(DocumentScripts.Status);
                total = Int(status, "pages");
                var last = Math.Max(total ?? 0, seen.Count == 0 ? 0 : seen.Keys.Max());
                var missing = Enumerable.Range(1, last).Where(n => !seen.ContainsKey(n)).ToList();
                var thin = revisited ? [] : seen.Where(p => Thin(p.Value.Fill)).Select(p => p.Key).ToList();
                if (missing.Count == 0 && thin.Count == 0) break;

                if (missing.Count > 0) log($"doc: going back for {missing.Count} pages");
                if (thin.Count > 0) log($"doc: going back to {thin.Count} pages that were not filled in");
                revisited = true;
                foreach (var number in missing.Concat(thin).Order())
                {
                    if (DateTime.UtcNow > deadline) break;
                    await frame.EvaluateAsync<bool>(DocumentScripts.ScrollToPage, $"Page {number}");
                    await WaitForFillAsync(frame, ct);
                    await CollectAsync(frame, seen, rendered);
                }

                if (Enumerable.Range(1, total ?? 0).All(seen.ContainsKey)) break;
                still = 0;
            }
        }

        var pages = seen.OrderBy(p => p.Key).Select(p => new PageHtml(p.Key, p.Value.Html)).ToList();
        var images = rendered.Select(r => new RenderedImage(r.Key.Item1, r.Key.Item2, r.Value)).ToList();
        return (pages, images, new StatusInfo(Int(status, "pages"), Int(status, "words"), Str(status, "mode")));
    }

    /// <summary>
    /// A page that looks laid out but not filled in: paragraph shells without text, or most
    /// paragraphs empty. (A page of deliberate blank lines is read twice, which costs only time.)
    /// </summary>
    internal static bool Thin(PageFill fill) =>
        fill.Shells > 0 || (fill.Paragraphs >= 6 && fill.Filled * 2 < fill.Paragraphs);

    /// <summary>
    /// Waits until Word has filled in the pages on screen: no paragraph shells left and the text
    /// unchanged between two readings, for at most five seconds.
    /// </summary>
    private static async Task WaitForFillAsync(IFrame frame, CancellationToken ct)
    {
        await Task.Delay(SettleTime, ct);
        var until = DateTime.UtcNow + MaxFillWait;
        var previous = await VisibleFillAsync(frame);
        while (DateTime.UtcNow < until)
        {
            await Task.Delay(FillPoll, ct);
            var now = await VisibleFillAsync(frame);
            if (now.Shells == 0 && now.Chars == previous.Chars) return;
            previous = now;
        }
    }

    private static async Task<(int Chars, int Shells)> VisibleFillAsync(IFrame frame)
    {
        try
        {
            var fill = await frame.EvaluateAsync<JsonElement>(DocumentScripts.VisibleFill);
            return (Int(fill, "chars") ?? 0, Int(fill, "shells") ?? 0);
        }
        catch (PlaywrightException)
        {
            return (0, 0);
        }
    }

    /// <summary>
    /// Adds the pages on screen, keeping for each page its fullest copy: Word fills pages in after
    /// laying them out, and empties them again as they scroll away.
    /// </summary>
    private static async Task CollectAsync(IFrame frame, Dictionary<int, PageCopy> seen, Dictionary<(int, int), string> rendered)
    {
        var result = await frame.EvaluateAsync<JsonElement>(DocumentScripts.Pages);
        foreach (var page in result.GetProperty("pages").EnumerateArray())
        {
            if (PageLabel().Match(page.GetProperty("label").GetString() ?? "") is { Success: true } m)
            {
                var number = int.Parse(m.Groups[1].Value);
                var html = page.GetProperty("html").GetString()!;
                var fill = WordHtmlParser.Fill(html);
                if (!seen.TryGetValue(number, out var old) || Better(fill, old.Fill)) seen[number] = new PageCopy(html, fill);
            }
        }

        foreach (var image in result.GetProperty("rendered").EnumerateArray())
        {
            if (PageLabel().Match(image.GetProperty("label").GetString() ?? "") is { Success: true } m)
            {
                rendered[(int.Parse(m.Groups[1].Value), image.GetProperty("index").GetInt32())] = image.GetProperty("dataUrl").GetString()!;
            }
        }
    }

    /// <summary>
    /// Whether a new copy of a page replaces the one kept: more text, or as much text with no more
    /// shells (a later copy also carries marks Word adds late, such as comment highlights).
    /// </summary>
    internal static bool Better(PageFill now, PageFill kept) =>
        now.Characters > kept.Characters || (now.Characters == kept.Characters && now.Shells <= kept.Shells);
    /// <summary>
    /// Reads every footnote (or endnote): opens the note panel from the first mark, then steps
    /// through the notes with the panel's Next button.
    /// </summary>
    private static async Task<IReadOnlyList<CapturedNote>> ReadNotesAsync(IFrame frame, List<PageHtml> pages, string kind,
        DateTime deadline, Action<string> log, CancellationToken ct)
    {
        var marker = $"{kind} FootnoteEndnoteWithHitArea";
        var first = pages.FirstOrDefault(p => p.Html.Contains(marker, StringComparison.Ordinal));
        if (first is null) return [];

        var notes = new List<CapturedNote>();
        try
        {
            await frame.EvaluateAsync<bool>(DocumentScripts.ScrollToPage, $"Page {first.Number}");
            await Task.Delay(SettleTime, ct);
            var mark = frame.Locator($".{kind}.FootnoteEndnoteWithHitArea").First;
            await mark.ClickAsync(new() { Force = true, Timeout = 10_000 });

            var panel = await WaitForPanelAsync(frame, current: null, ct);
            if (panel is null)
            {
                // The click closed a panel that was already open; open it again.
                await mark.ClickAsync(new() { Force = true, Timeout = 10_000 });
                panel = await WaitForPanelAsync(frame, current: null, ct);
            }

            while (panel is { } shown && DateTime.UtcNow < deadline)
            {
                notes.Add(new CapturedNote(shown.Current.ToString(), shown.Html));
                if (shown.NextDisabled || shown.Current >= shown.Total) break;
                await frame.Locator("#FootnoteEndnoteNextButton").ClickAsync(new() { Timeout = 10_000 });
                panel = await WaitForPanelAsync(frame, shown.Current, ct);
            }

            await mark.ClickAsync(new() { Force = true, Timeout = 10_000 });
            await Task.Delay(300, ct);
            log($"doc: read {notes.Count} {kind.ToLowerInvariant()}s");
        }
        catch (Exception ex) when (ex is PlaywrightException or TimeoutException)
        {
            log($"doc: could not read the {kind.ToLowerInvariant()}s: {BrowserSession.FirstLine(ex.Message)}");
        }

        return notes;
    }

    private sealed record NotePanelState(int Current, int Total, bool NextDisabled, string Html);

    private static async Task<NotePanelState?> WaitForPanelAsync(IFrame frame, int? current, CancellationToken ct)
    {
        for (var i = 0; i < 20; i++)
        {
            await Task.Delay(250, ct);
            var state = await frame.EvaluateAsync<JsonElement>(DocumentScripts.NotePanel);
            if (!state.GetProperty("visible").GetBoolean()) continue;
            var shown = state.GetProperty("current").GetInt32();
            var html = state.GetProperty("html").GetString() ?? "";
            if (html.Length == 0 || shown == 0 || shown == current) continue;
            return new NotePanelState(shown, state.GetProperty("total").GetInt32(), state.GetProperty("nextDisabled").GetBoolean(), html);
        }

        return null;
    }

    /// <summary>
    /// Opens the comments pane and reads every thread, open and resolved, scrolling the list
    /// (it only builds the cards near view) and expanding collapsed replies.
    /// </summary>
    private static async Task<IReadOnlyList<CapturedThread>> ReadCommentsAsync(IFrame frame, IPage page, DateTime deadline,
        Action<string> log, CancellationToken ct)
    {
        if (!await OpenCommentsAsync(frame, log, ct)) return [];

        var threads = new List<(string Id, CapturedThread Thread)>();
        int? expected = null;
        var quiet = 0;
        var started = DateTime.UtcNow;
        await frame.EvaluateAsync<double>(DocumentScripts.ScrollComments, 0);
        while (DateTime.UtcNow < deadline)
        {
            ct.ThrowIfCancellationRequested();
            await Task.Delay(700, ct);
            var view = await frame.EvaluateAsync<JsonElement>(DocumentScripts.CommentCards);
            expected = Int(view, "count") ?? expected;
            var added = false;
            foreach (var card in view.GetProperty("cards").EnumerateArray())
            {
                var id = card.GetProperty("id").GetString()!;
                if (threads.Any(t => t.Id == id)) continue;
                var current = card;
                if (card.GetProperty("more").GetBoolean())
                {
                    try
                    {
                        await frame.Locator($"[id='{id}']").GetByText(new Regex(@"^\d+ more repl")).First.ClickAsync(new() { Timeout = 5_000 });
                        await Task.Delay(800, ct);
                        var again = await frame.EvaluateAsync<JsonElement>(DocumentScripts.CommentCards);
                        current = again.GetProperty("cards").EnumerateArray().FirstOrDefault(c => c.GetProperty("id").GetString() == id);
                        if (current.ValueKind == JsonValueKind.Undefined) current = card;
                    }
                    catch (PlaywrightException ex)
                    {
                        log($"doc: could not expand the replies of a comment: {BrowserSession.FirstLine(ex.Message)}");
                    }
                }

                threads.Add((id, Thread(current)));
                added = true;
            }

            // No pane after a while means the document has no comments to show.
            if (threads.Count == 0 && view.GetProperty("cards").GetArrayLength() == 0 && DateTime.UtcNow - started > TimeSpan.FromSeconds(8)) break;
            if (expected is { } n && threads.Count >= n) break;
            var end = view.GetProperty("end").GetBoolean();
            quiet = added ? 0 : quiet + 1;
            if (end && quiet >= 2) break;
            await frame.EvaluateAsync<double>(DocumentScripts.ScrollComments, null);
        }

        if (expected is { } count && threads.Count != count)
        {
            log($"doc: the comments pane lists {count} threads, but {threads.Count} were read");
        }

        log($"doc: read {threads.Count} comment threads ({threads.Count(t => t.Thread.Resolved)} resolved)");
        return threads.Select(t => t.Thread).ToList();
    }

    /// <summary>
    /// Opens the comments pane, unless it is open, and waits until its list stops changing.
    /// False when there is no Comments button or it cannot be clicked.
    /// </summary>
    private static async Task<bool> OpenCommentsAsync(IFrame frame, Action<string> log, CancellationToken ct)
    {
        if (await frame.EvaluateAsync<bool>(DocumentScripts.CommentsPaneOpen)) return true;
        var button = frame.GetByRole(AriaRole.Button, new() { Name = "Comments", Exact = true });
        try
        {
            if (await button.CountAsync() == 0)
            {
                log("doc: no Comments button; comments not read");
                return false;
            }

            await button.First.ClickAsync(new() { Timeout = 10_000 });
        }
        catch (PlaywrightException ex)
        {
            log($"doc: could not open the comments pane: {BrowserSession.FirstLine(ex.Message)}");
            return false;
        }

        // Settled: the same cards and count three times in a row, or 15 seconds.
        var last = "";
        var same = 0;
        var until = DateTime.UtcNow + TimeSpan.FromSeconds(15);
        while (DateTime.UtcNow < until && same < 3)
        {
            await Task.Delay(700, ct);
            var view = await frame.EvaluateAsync<JsonElement>(DocumentScripts.CommentCards);
            var key = $"{Int(view, "count")}/{view.GetProperty("cards").GetArrayLength()}";
            same = key == last ? same + 1 : 0;
            last = key;
        }

        return true;
    }

    private static CapturedThread Thread(JsonElement card)
    {
        var label = card.GetProperty("label").GetString() ?? "";
        var resolved = label.StartsWith("Resolved", StringComparison.OrdinalIgnoreCase);
        var posts = new List<CapturedPost>();
        foreach (var post in card.GetProperty("posts").EnumerateArray())
        {
            var postLabel = (post.GetProperty("label").GetString() ?? "").Trim();
            var html = post.GetProperty("html").GetString() ?? "";
            var author = Str(post, "author") ?? "";
            var when = Str(post, "when") ?? "";
            if (PostLabel().Match(postLabel) is { Success: true } m)
            {
                if (author.Length == 0) author = m.Groups["author"].Value.Trim();
                if (when.Length == 0) when = m.Groups["when"].Value.Trim();
            }

            posts.Add(new CapturedPost(author, when, html));
        }

        return new CapturedThread(resolved, posts);
    }

    private static int? Int(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number ? v.GetInt32() : null;

    private static string? Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : null;

    private static DateTime Min(DateTime a, DateTime b) => a < b ? a : b;
}
