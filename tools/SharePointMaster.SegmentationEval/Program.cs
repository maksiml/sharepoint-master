// Scores `spm segments` against ground truth. For tuning the segmentation; not shipped.
//
//   dotnet run --project tools/SharePointMaster.SegmentationEval -c Release -- <pairs...> [--verbose]
//
// Each pair is "<video.mp4>=<truth.json>". The truth format is described in documentation/Design.md
// under "Video segmentation". Videos and truth files are kept outside the repository.
using System.Diagnostics;
using System.Text.Json;
using SharePointMaster.Core.Segmentation;

var verbose = args.Contains("--verbose");
var pairs = args.Where(a => a != "--verbose").ToList();
if (pairs.Count == 0)
{
    Console.Error.WriteLine("usage: <video.mp4>=<truth.json> [...] [--verbose]");
    return 2;
}

const long BoundaryToleranceMs = 3000;
const long SlideToleranceMs = 2500;
var total = new Totals();

foreach (var pair in pairs)
{
    var split = pair.LastIndexOf('=');
    var (video, truthFile) = (pair[..split], pair[(split + 1)..]);
    var truth = JsonDocument.Parse(File.ReadAllText(truthFile)).RootElement;
    var name = truth.TryGetProperty("recording", out var r) ? r.GetString() : Path.GetFileName(video);

    var watch = Stopwatch.StartNew();
    var result = await VideoSegmenter.AnalyzeAsync(video, new SegmentOptions());
    var seconds = watch.Elapsed.TotalSeconds;

    var truthSegments = truth.GetProperty("segments").EnumerateArray()
        .Select(s => (Start: s.GetProperty("startMs").GetInt64(), End: s.GetProperty("endMs").GetInt64(), Type: s.GetProperty("type").GetString()!))
        .ToList();

    // Frame accuracy on a half-second grid; UNKNOWN in the truth is not scored.
    int ok = 0, scored = 0;
    for (long t = 250; t < result.DurationMs; t += 500)
    {
        var expected = truthSegments.FirstOrDefault(s => s.Start <= t && t < s.End).Type;
        if (expected is null or "UNKNOWN") continue;
        var actual = result.Segments.FirstOrDefault(s => s.StartMs <= t && t < s.EndMs)?.Type;
        scored++;
        if (actual is { } a && SegmentsFormatterLabel(a) == expected) ok++;
    }

    // Boundaries where the label changes, ignoring UNKNOWN gaps (their middle counts).
    var truthBoundaries = new List<long>();
    (string Type, long End)? last = null;
    foreach (var s in truthSegments.Where(s => s.Type != "UNKNOWN"))
    {
        if (last is { } l && l.Type != s.Type) truthBoundaries.Add((l.End + s.Start) / 2);
        last = (s.Type, s.End);
    }

    var predictedBoundaries = result.Segments.Skip(1).Select(s => s.StartMs).ToList();
    var (bRecall, bPrecision) = Match(truthBoundaries, predictedBoundaries, BoundaryToleranceMs);

    // Slide changes: every truth slide entry (new slide or build) against every predicted state.
    var truthSlides = truth.TryGetProperty("slides", out var sl)
        ? sl.EnumerateArray().Select(x => (At: x.GetProperty("startMs").GetInt64(),
            Build: x.TryGetProperty("animationStep", out var step) && step.GetInt32() > 1)).ToList()
        : [];
    var predictedSlides = result.Slides
        .SelectMany(s => new[] { (At: s.StartMs, Build: false) }.Concat(s.Steps.Select(x => (At: x, Build: true))))
        .OrderBy(x => x.At).ToList();
    var (sRecall, sPrecision) = Match(truthSlides.Select(x => x.At).ToList(), predictedSlides.Select(x => x.At).ToList(), SlideToleranceMs);
    int kindOk = 0, kindAll = 0;
    foreach (var t in truthSlides)
    {
        var nearest = predictedSlides.Where(p => Math.Abs(p.At - t.At) <= SlideToleranceMs).OrderBy(p => Math.Abs(p.At - t.At)).ToList();
        if (nearest.Count == 0) continue;
        kindAll++;
        if (nearest[0].Build == t.Build) kindOk++;
    }

    Console.WriteLine($"{name}: {seconds:F1}s, frames {Pct(ok, scored)}, boundaries {bRecall}/{truthBoundaries.Count} found "
                      + $"({bPrecision}/{predictedBoundaries.Count} right), slide changes {sRecall}/{truthSlides.Count} found "
                      + $"({sPrecision}/{predictedSlides.Count} right), build/slide {kindOk}/{kindAll}");
    if (verbose)
    {
        Console.WriteLine("  segments: " + string.Join(" ", result.Segments.Select(s => $"{s.Type.ToString()[0]}{s.StartMs / 1000.0:F0}-{s.EndMs / 1000.0:F0}")));
        Console.WriteLine("  truth slides: " + string.Join(" ", truthSlides.Select(x => $"{x.At / 1000.0:F1}{(x.Build ? "b" : "")}")));
        Console.WriteLine("  found slides: " + string.Join(" ", result.Slides.Select(s =>
            $"[{s.Number}{(s.Revisit ? "r" : "")}] {s.StartMs / 1000.0:F1}" + string.Concat(s.Steps.Select(x => $" {x / 1000.0:F1}b")))));
    }

    total.Add(ok, scored, bRecall, truthBoundaries.Count, bPrecision, predictedBoundaries.Count,
        sRecall, truthSlides.Count, sPrecision, predictedSlides.Count, kindOk, kindAll);
}

Console.WriteLine($"TOTAL: frames {Pct(total.Ok, total.Scored)}, boundaries {total.BRecall}/{total.BTruth} found "
                  + $"({total.BPrecision}/{total.BPredicted} right), slide changes {total.SRecall}/{total.STruth} found "
                  + $"({total.SPrecision}/{total.SPredicted} right), build/slide {total.KindOk}/{total.KindAll}");
return 0;

static string SegmentsFormatterLabel(SegmentType type) => type.ToString().ToUpperInvariant();

static string Pct(int a, int b) => b == 0 ? "n/a" : $"{100.0 * a / b:F1}%";

static (int Recall, int Precision) Match(List<long> truth, List<long> predicted, long tolerance) =>
    (truth.Count(t => predicted.Any(p => Math.Abs(p - t) <= tolerance)),
     predicted.Count(p => truth.Any(t => Math.Abs(p - t) <= tolerance)));

internal sealed class Totals
{
    public int Ok, Scored, BRecall, BTruth, BPrecision, BPredicted, SRecall, STruth, SPrecision, SPredicted, KindOk, KindAll;

    public void Add(params int[] v)
    {
        Ok += v[0]; Scored += v[1]; BRecall += v[2]; BTruth += v[3]; BPrecision += v[4]; BPredicted += v[5];
        SRecall += v[6]; STruth += v[7]; SPrecision += v[8]; SPredicted += v[9]; KindOk += v[10]; KindAll += v[11];
    }
}
