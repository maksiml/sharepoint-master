using System.Text;
using System.Text.Json;
using SharePointMaster.Core.Documents;

// Scores 'spm doc' against mock documents with known content.
//
//   DocumentEval run <captures> <mocks> [out]
//       <captures>: a directory of capture files (<id>.capture.json, saved with 'spm doc --save-capture'),
//                   or of probe directories (d<id>\Page-N.html).
//       <mocks>:    the control folder: "Doc <id> - <name>\Doc <id> - <name>.md" and ".truth.json".
//       [out]:      where to write the converted Markdown (default: a temporary directory).
//
//   DocumentEval diff <capture> <expected.md>
//       Converts one capture and prints every line that differs.
//
//   DocumentEval cover <capture> <paragraphs.txt> [--infer-headings]
//       Converts one capture and lists the paragraphs of a text list (one per line) that do not appear
//       in the Markdown once its formatting is removed; also counts the links.
//
//   DocumentEval stats <capture>
//       How completely each page was filled in when captured, and the words read against Word's
//       count. Prints counts only, no document text, so it can be run on confidential documents.
//
// The mock documents and captures hold document content: keep them out of the repository.

if (args.Length == 2 && args[0] == "tables")
{
    // The shape of the tables after parsing: rows with their index, cells and what each cell holds.
    var capture = Load(args[1]);
    void Show(IReadOnlyList<Block> blocks, int depth)
    {
        foreach (var block in blocks)
        {
            if (block is not Table table) continue;
            Console.WriteLine($"{new string(' ', depth * 2)}table: {table.Rows.Count} rows");
            foreach (var row in table.Rows)
            {
                var cells = row.Cells.Select(c => $"{c.Blocks.OfType<Paragraph>().Count(p => !p.IsEmpty)}p{(c.Blocks.OfType<Table>().Any() ? "+t" : "")}");
                Console.WriteLine($"{new string(' ', depth * 2 + 2)}row {row.Index?.ToString() ?? "?"}: {string.Join(" | ", cells)}");
                foreach (var cell in row.Cells) Show(cell.Blocks, depth + 2);
            }
        }
    }

    Show(WordHtmlParser.Parse(capture).Blocks, 0);
    return 0;
}

if (args.Length == 2 && args[0] == "stats")
{
    var capture = Load(args[1]);
    Console.WriteLine($"{"page",4} {"paragraphs",10} {"filled",6} {"shells",6} {"chars",7} {"words",6}");
    var sum = new PageFill(0, 0, 0, 0, 0);
    for (var i = 0; i < capture.Pages.Count; i++)
    {
        var fill = WordHtmlParser.Fill(capture.Pages[i]);
        Console.WriteLine($"{i + 1,4} {fill.Paragraphs,10} {fill.Filled,6} {fill.Shells,6} {fill.Characters,7} {fill.Words,6}");
        sum = new PageFill(sum.Paragraphs + fill.Paragraphs, sum.Filled + fill.Filled, sum.Shells + fill.Shells,
            sum.Characters + fill.Characters, sum.Words + fill.Words);
    }

    var stats = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture).Stats;
    Console.WriteLine($"{"all",4} {sum.Paragraphs,10} {sum.Filled,6} {sum.Shells,6} {sum.Characters,7} {sum.Words,6}");
    Console.WriteLine($"Word counts {capture.WordCount?.ToString() ?? "?"} words on {capture.PageCount?.ToString() ?? "?"} pages; "
                      + $"captured {capture.Pages.Count} pages, {sum.Words} words in the pages, {stats.Links} links, {stats.Tables} tables");
    return 0;
}

if (args.Length >= 3 && args[0] == "cover")
{
    var capture = Load(args[1]);
    var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture, new MarkdownOptions(InferHeadings: args.Contains("--infer-headings")));
    var text = Flat(result.Markdown);
    var expected = File.ReadAllLines(args[2]).Where(l => l.Trim().Length > 0).ToList();
    // In order: each paragraph must appear after the one before it (the text reuses sentences).
    var missing = new List<string>();
    var at = 0;
    foreach (var p in expected)
    {
        var found = text.IndexOf(Flat(p).Trim(), at, StringComparison.Ordinal);
        if (found < 0) missing.Add(p);
        else at = found + Flat(p).Trim().Length;
    }
    foreach (var line in missing) Console.WriteLine("missing: " + line);
    var completeness = DocumentCompleteness.Check(capture);
    Console.WriteLine($"paragraphs {expected.Count - missing.Count}/{expected.Count} in order, markdown words {text.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length}, links {result.Stats.Links}, tables {result.Stats.Tables}, "
                      + $"headings {result.Stats.Headings}, words {completeness.CapturedWords} of {completeness.ExpectedWords?.ToString() ?? "?"}, "
                      + $"complete {completeness.Complete}");
    return 0;
}

if (args.Length < 3 || args[0] is not ("run" or "diff"))
{
    Console.Error.WriteLine("usage: DocumentEval run <captures> <mocks> [out] | diff <capture> <expected.md> | cover <capture> <paragraphs.txt> | stats <capture>");
    return 2;
}

if (args[0] == "diff")
{
    var capture = Load(args[1]);
    var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture);
    var expected = File.ReadAllText(args[2]);
    var score = Compare(result.Markdown, expected);
    foreach (var line in score.Missing) Console.WriteLine("- " + line);
    foreach (var line in score.Extra) Console.WriteLine("+ " + line);
    Console.WriteLine($"lines {score.Matched}/{score.Expected}, extra {score.Extra.Count}");
    return 0;
}

var outRoot = args.Length > 3 ? args[3] : Path.Combine(Path.GetTempPath(), "spm-doc-eval");
var mocks = Directory.GetDirectories(args[2]).ToDictionary(d => Id(Path.GetFileName(d)), d => d);
var total = (matched: 0, expected: 0, checks: 0, checksFound: 0);
Console.WriteLine($"{"doc",-5} {"lines",11} {"extra",6} {"checks",9} {"images",9}  missing checks");
foreach (var input in Inputs(args[1]).OrderBy(i => i.Id, StringComparer.Ordinal))
{
    if (!mocks.TryGetValue(input.Id, out var mock)) continue;
    var name = Path.GetFileName(mock);
    var expectedPath = Path.Combine(mock, name + ".md");
    if (!File.Exists(expectedPath)) continue;

    var capture = Load(input.Path);
    var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture);
    var dir = Path.Combine(outRoot, name);
    if (Directory.Exists(dir)) Directory.Delete(dir, true);
    Directory.CreateDirectory(dir);
    File.WriteAllText(Path.Combine(dir, name + ".md"), result.Markdown, new UTF8Encoding(false));
    foreach (var image in result.Images)
    {
        var path = Path.Combine(dir, image.RelativePath);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllBytes(path, image.Data);
    }

    var score = Compare(result.Markdown, File.ReadAllText(expectedPath));
    var checks = Checks(Path.Combine(mock, name + ".truth.json"));
    var missingChecks = checks.Where(c => !Normalize(result.Markdown).Contains(Normalize(c.Markdown))).ToList();
    var expectedImages = Directory.Exists(Path.Combine(mock, "images")) ? Directory.GetFiles(Path.Combine(mock, "images")).Length : 0;
    Console.WriteLine($"{input.Id,-5} {score.Matched,5}/{score.Expected,-5} {score.Extra.Count,6} {checks.Count - missingChecks.Count,4}/{checks.Count,-4} {result.Images.Count,4}/{expectedImages,-4}  "
                      + string.Join(", ", missingChecks.Select(c => c.Feature).Distinct()));
    total = (total.matched + score.Matched, total.expected + score.Expected, total.checks + checks.Count, total.checksFound + checks.Count - missingChecks.Count);
}

Console.WriteLine($"total lines {total.matched}/{total.expected}, checks {total.checksFound}/{total.checks}; output in {outRoot}");
return 0;

static IEnumerable<(string Id, string Path)> Inputs(string root)
{
    foreach (var file in Directory.GetFiles(root, "*.capture.json"))
        yield return (Path.GetFileName(file).Split('.')[0], file);
    foreach (var dir in Directory.GetDirectories(root))
    {
        var name = Path.GetFileName(dir);
        if (name.Length > 1 && name[0] == 'd' && Directory.GetFiles(dir, "Page-*.html").Length > 0) yield return (name[1..], dir);
    }
}

static string Id(string folder) => folder.StartsWith("Doc ", StringComparison.Ordinal) ? folder[4..].Split(' ')[0] : folder;

static DocumentCapture Load(string path)
{
    if (File.Exists(path)) return JsonSerializer.Deserialize<DocumentCapture>(File.ReadAllText(path))!;
    var pages = Directory.GetFiles(path, "Page-*.html")
        .OrderBy(f => int.Parse(Path.GetFileNameWithoutExtension(f)[5..]))
        .Select(File.ReadAllText).ToList();
    return new DocumentCapture { Url = path, Pages = pages };
}

static List<(string Feature, string Markdown)> Checks(string truthPath)
{
    if (!File.Exists(truthPath)) return [];
    using var json = JsonDocument.Parse(File.ReadAllText(truthPath));
    if (!json.RootElement.TryGetProperty("checks", out var checks)) return [];
    return checks.EnumerateArray()
        .Select(c => (c.GetProperty("feature").GetString() ?? "", c.GetProperty("markdown").GetString() ?? ""))
        .ToList();
}

static string Normalize(string text) => text.Replace("\r\n", "\n");

// Markdown as plain text: no emphasis, links as their text, escapes and breaks removed, spaces collapsed.
static string Flat(string markdown)
{
    var s = System.Text.RegularExpressions.Regex.Replace(markdown, @"!?\[([^\]]*)\]\([^)]*\)", "$1");
    s = System.Text.RegularExpressions.Regex.Replace(s, @"<(https?://[^>]+|mailto:[^>]+)>", "$1");
    s = s.Replace("<br>", " ").Replace("&nbsp;", " ").Replace("<u>", "").Replace("</u>", "").Replace("<sup>", "").Replace("</sup>", "")
        .Replace("<sub>", "").Replace("</sub>", "").Replace("**", "").Replace("~~", "").Replace("\\", "");
    s = System.Text.RegularExpressions.Regex.Replace(s, @"(?<![\w*])\*(?=\S)|(?<=\S)\*(?![\w*])", "");
    s = s.Replace('|', ' ').Replace('\u00A0', ' ');
    return System.Text.RegularExpressions.Regex.Replace(s, @"\s+", " ");
}

static Score Compare(string actual, string expected)
{
    static List<string> Lines(string text) => Normalize(text).Split('\n').Select(l => l.TrimEnd()).Where(l => l.Trim().Length > 0).ToList();
    var actualLines = Lines(actual);
    var expectedLines = Lines(expected);
    var pool = actualLines.GroupBy(l => l).ToDictionary(g => g.Key, g => g.Count());
    var missing = new List<string>();
    var matched = 0;
    foreach (var line in expectedLines)
    {
        if (pool.TryGetValue(line, out var n) && n > 0) { pool[line] = n - 1; matched++; }
        else missing.Add(line);
    }

    var extra = pool.Where(p => p.Value > 0).SelectMany(p => Enumerable.Repeat(p.Key, p.Value)).ToList();
    extra = actualLines.Where(extra.Contains).Distinct().ToList();
    return new Score(matched, expectedLines.Count, missing, extra);
}

internal sealed record Score(int Matched, int Expected, List<string> Missing, List<string> Extra);
