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
// The mock documents and captures hold document content: keep them out of the repository.

if (args.Length < 3 || args[0] is not ("run" or "diff"))
{
    Console.Error.WriteLine("usage: DocumentEval run <captures> <mocks> [out] | diff <capture> <expected.md>");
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
