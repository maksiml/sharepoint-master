using System.CommandLine;
using System.Text;
using SharePointMaster.Cli;
using SharePointMaster.Core;
using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Diagnostics;
using SharePointMaster.Core.Documents;
using SharePointMaster.Core.Extraction;
using SharePointMaster.Core.Formatting;
using SharePointMaster.Core.Media;
using SharePointMaster.Core.Model;
using SharePointMaster.Core.Segmentation;

Console.OutputEncoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

// ---- global options -------------------------------------------------------------------------

var jsonOption = new Option<bool>("--json")
{
    Description = "Write the result, and any error, as JSON on standard output.",
    Recursive = true,
};
var verboseOption = new Option<bool>("--verbose")
{
    Description = "Write progress to standard error.",
    Recursive = true,
};
var headedOption = new Option<bool>("--headed")
{
    Description = "Show the browser window. For debugging.",
    Recursive = true,
};

var root = new RootCommand("Retrieves content from Microsoft SharePoint by automating Microsoft Edge.");
root.Options.Add(jsonOption);
root.Options.Add(verboseOption);
root.Options.Add(headedOption);

// ---- transcript -----------------------------------------------------------------------------

var transcriptUrl = new Argument<string>("url") { Description = "Address of the recording (the player page or a sharing link)." };
var formatOption = new Option<string?>("--format")
{
    Description = "Output format: json, vtt or md. Default: md, or json when --json is given.",
};
formatOption.AcceptOnlyFromAmong("json", "vtt", "md");
var outOption = new Option<string?>("--out") { Description = "Write the transcript to this file instead of standard output." };
var transcriptTimeout = TimeoutOption(120);
var strategyOption = new Option<string>("--strategy")
{
    Description = "How to read the transcript: auto (pane, then network capture), dom or network.",
    DefaultValueFactory = _ => "auto",
};
strategyOption.AcceptOnlyFromAmong("auto", "dom", "network");

var transcriptCommand = new Command("transcript", "Writes the transcript of a meeting recording.");
transcriptCommand.Arguments.Add(transcriptUrl);
transcriptCommand.Options.Add(formatOption);
transcriptCommand.Options.Add(outOption);
transcriptCommand.Options.Add(transcriptTimeout);
transcriptCommand.Options.Add(strategyOption);
transcriptCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = Navigation.ValidateUrl(parse.GetValue(transcriptUrl)!);
    var format = Enum.Parse<TranscriptFormat>(parse.GetValue(formatOption) ?? (context.Json ? "json" : "md"), ignoreCase: true);
    var strategy = Enum.Parse<ExtractionStrategy>(parse.GetValue(strategyOption)!, ignoreCase: true);
    var outPath = parse.GetValue(outOption);

    await using var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct);
    var transcript = await TranscriptExtractor.ExtractAsync(session.Page,
        new ExtractOptions(url, Seconds(parse, transcriptTimeout), strategy, context.Log), ct);
    var text = TranscriptFormatter.Format(transcript, format);

    if (outPath is null)
    {
        Console.Out.Write(text);
        return;
    }

    var fullPath = Path.GetFullPath(outPath);
    Directory.CreateDirectory(Path.GetDirectoryName(fullPath)!);
    await File.WriteAllTextAsync(fullPath, text, new UTF8Encoding(false), ct);
    context.Result(
        new
        {
            ok = true,
            @out = fullPath,
            format = format.ToString().ToLowerInvariant(),
            strategy = transcript.Strategy,
            entryCount = transcript.Entries.Count,
        },
        $"Wrote {transcript.Entries.Count} entries to {fullPath} (read from: {transcript.Strategy}).");
}));
root.Subcommands.Add(transcriptCommand);

// ---- video ----------------------------------------------------------------------------------

var videoUrl = new Argument<string>("url") { Description = "Address of the recording (the player page or a sharing link)." };
var videoOut = new Option<string?>("--out")
{
    Description = "Where to write the MP4. A directory keeps the recording's name. Default: <title>.mp4 in the current directory.",
};
var videoTimeout = TimeoutOption(600);
var videoRate = new Option<double>("--rate")
{
    Description = "Playback speed used while capturing. Higher is faster but may stall. Default: 16.",
    DefaultValueFactory = _ => 16,
};
videoRate.Validators.Add(result =>
{
    if (result.GetValueOrDefault<double>() is <= 0 or > 64) result.AddError("--rate must be between 0 and 64.");
});

var videoCommand = new Command("video", "Downloads the video of a meeting recording as an MP4.");
videoCommand.Arguments.Add(videoUrl);
videoCommand.Options.Add(videoOut);
videoCommand.Options.Add(videoTimeout);
videoCommand.Options.Add(videoRate);
videoCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = Navigation.ValidateUrl(parse.GetValue(videoUrl)!);
    var options = new VideoOptions(url, parse.GetValue(videoOut), Seconds(parse, videoTimeout),
        parse.GetValue(videoRate), context.Log);

    await using var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct);
    var result = await VideoDownloader.DownloadAsync(session, options, ct);

    context.Result(
        new
        {
            ok = true,
            @out = result.Out,
            title = result.Title,
            durationSeconds = result.DurationSeconds,
            fileSeconds = result.OutSeconds,
            bytes = result.Bytes,
            videoFragments = result.VideoFragments,
            audioFragments = result.AudioFragments,
        },
        $"Wrote {result.Bytes:N0} bytes ({TimeSpan.FromSeconds(result.DurationSeconds):hh\\:mm\\:ss}) to {result.Out}.",
        humanToStdout: true);
}));
root.Subcommands.Add(videoCommand);

// ---- segments -------------------------------------------------------------------------------

var segmentsInput = new Argument<string>("input")
{
    Description = "A local video file, or the address of a recording (then the video is downloaded first, as with 'spm video').",
};
var segmentsFormat = new Option<string?>("--format")
{
    Description = "Output format: json, vtt (chapters) or md. Default: md, or json when --json is given.",
};
segmentsFormat.AcceptOnlyFromAmong("json", "vtt", "md");
var segmentsOut = new Option<string?>("--out") { Description = "Write the result to this file instead of standard output." };
var segmentsSlides = new Option<string?>("--slides") { Description = "Save a picture of every slide (PNG) in this directory." };
var segmentsTranscript = new Option<string?>("--transcript")
{
    Description = "A transcript saved with 'spm transcript --format json', to attach what was said to each segment and slide.",
};
var segmentsVideo = new Option<string?>("--video")
{
    Description = "With an address: keep the downloaded video at this path. Default: a temporary file, deleted afterwards.",
};
var segmentsNoTranscript = new Option<bool>("--no-transcript")
{
    Description = "With an address: do not fetch the transcript.",
};
var segmentsTimeout = TimeoutOption(1800);

var segmentsCommand = new Command("segments",
    "Marks what a recording shows when: people, slides or a demo, and each slide. Needs ffmpeg.");
segmentsCommand.Arguments.Add(segmentsInput);
segmentsCommand.Options.Add(segmentsFormat);
segmentsCommand.Options.Add(segmentsOut);
segmentsCommand.Options.Add(segmentsSlides);
segmentsCommand.Options.Add(segmentsTranscript);
segmentsCommand.Options.Add(segmentsVideo);
segmentsCommand.Options.Add(segmentsNoTranscript);
segmentsCommand.Options.Add(segmentsTimeout);
segmentsCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var input = parse.GetValue(segmentsInput)!;
    var format = Enum.Parse<SegmentsFormat>(parse.GetValue(segmentsFormat) ?? (context.Json ? "json" : "md"), ignoreCase: true);
    var outPath = parse.GetValue(segmentsOut) is { } o ? Path.GetFullPath(o) : null;
    var slidesDir = parse.GetValue(segmentsSlides) is { } d ? Path.GetFullPath(d) : null;
    var keepVideo = parse.GetValue(segmentsVideo);

    Transcript? transcript = null;
    if (parse.GetValue(segmentsTranscript) is { } transcriptFile)
    {
        if (!File.Exists(transcriptFile)) throw new SpmException(ExitCode.Usage, $"The file '{transcriptFile}' does not exist.");
        transcript = TranscriptFormatter.FromJson(await File.ReadAllTextAsync(transcriptFile, ct));
    }

    SegmentationResult result;
    string? videoPath = null;
    string? transcriptError = null;
    if (File.Exists(input))
    {
        Ffmpeg.Locate();
        result = await VideoSegmenter.AnalyzeAsync(input, new SegmentOptions(slidesDir, transcript, context.Log), ct);
    }
    else
    {
        var url = Navigation.ValidateUrl(input);
        Ffmpeg.Locate();
        var tempDir = keepVideo is null ? Path.Combine(Path.GetTempPath(), "spm-segments-" + Guid.NewGuid().ToString("N")) : null;
        try
        {
            await using var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct);
            var video = await VideoDownloader.DownloadAsync(session,
                new VideoOptions(url, keepVideo ?? tempDir + Path.DirectorySeparatorChar, Seconds(parse, segmentsTimeout), Log: context.Log), ct);
            videoPath = keepVideo is null ? null : video.Out;

            if (transcript is null && !parse.GetValue(segmentsNoTranscript))
            {
                try
                {
                    transcript = await TranscriptExtractor.ExtractAsync(session.Page,
                        new ExtractOptions(url, TimeSpan.FromSeconds(120), ExtractionStrategy.Auto, context.Log), ct);
                }
                catch (SpmException ex) when (ex.Code is ExitCode.NoTranscript)
                {
                    context.Log("segments: the recording has no transcript; continuing without one");
                }
                catch (SpmException ex) when (ex.Code is ExitCode.Error or ExitCode.Timeout)
                {
                    // The video is already analysable; a transcript that could not be read should
                    // not throw that work away. Say so, on standard error and in the JSON result.
                    transcriptError = ex.Message;
                    Console.Error.WriteLine($"warning: could not read the transcript, continuing without it: {ex.Message}");
                }
            }

            result = await VideoSegmenter.AnalyzeAsync(video.Out, new SegmentOptions(slidesDir, transcript, context.Log), ct);
            result = result with { Source = url, Title = video.Title ?? result.Title };
        }
        finally
        {
            if (tempDir is not null)
            {
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }

    var text = SegmentsFormatter.Format(result, format, outPath is null ? null : Path.GetDirectoryName(outPath));
    if (outPath is null)
    {
        Console.Out.Write(text);
        return;
    }

    Directory.CreateDirectory(Path.GetDirectoryName(outPath)!);
    await File.WriteAllTextAsync(outPath, text, new UTF8Encoding(false), ct);
    context.Result(
        new
        {
            ok = true,
            @out = outPath,
            format = format.ToString().ToLowerInvariant(),
            segmentCount = result.Segments.Count,
            slideCount = result.Slides.Count,
            slides = slidesDir,
            video = videoPath,
            transcript = result.TranscriptStrategy is not null,
            transcriptError,
        },
        $"Wrote {result.Segments.Count} segments and {result.Slides.Count} slides to {outPath}.");
}));
root.Subcommands.Add(segmentsCommand);

// ---- clip -----------------------------------------------------------------------------------

var clipInput = new Argument<string>("input")
{
    Description = "A local video file, or the address of a recording (then only that part is played and captured).",
};
var clipFrom = new Option<string>("--from") { Description = "Start: seconds, mm:ss or hh:mm:ss.", Required = true };
var clipTo = new Option<string>("--to") { Description = "End: seconds, mm:ss or hh:mm:ss.", Required = true };
var clipOut = new Option<string>("--out") { Description = "The MP4 file to write.", Required = true };
var clipCopy = new Option<bool>("--copy")
{
    Description = "Copy instead of re-encoding: much faster, but the clip starts at the keyframe before --from.",
};
foreach (var option in new[] { clipFrom, clipTo })
{
    option.Validators.Add(result =>
    {
        if (Clipper.ParseTime(result.GetValueOrDefault<string>() ?? "") is null)
        {
            result.AddError($"{option.Name} must be seconds, mm:ss or hh:mm:ss.");
        }
    });
}

var clipTimeout = TimeoutOption(600);

var clipCommand = new Command("clip",
    "Cuts a time range out of a video file or a recording, for example one segment. Needs ffmpeg.");
clipCommand.Arguments.Add(clipInput);
clipCommand.Options.Add(clipFrom);
clipCommand.Options.Add(clipTo);
clipCommand.Options.Add(clipOut);
clipCommand.Options.Add(clipCopy);
clipCommand.Options.Add(clipTimeout);
clipCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var input = parse.GetValue(clipInput)!;
    var from = Clipper.ParseTime(parse.GetValue(clipFrom)!)!.Value;
    var to = Clipper.ParseTime(parse.GetValue(clipTo)!)!.Value;
    if (to <= from) throw new SpmException(ExitCode.Usage, "--to must be later than --from.");
    var output = Path.GetFullPath(parse.GetValue(clipOut)!);
    var copy = parse.GetValue(clipCopy);
    Directory.CreateDirectory(Path.GetDirectoryName(output)!);

    TimeSpan written;
    if (File.Exists(input))
    {
        var clip = await Clipper.ClipAsync(input, from, to, output, copy, ct);
        (to, written) = (clip.To, clip.Written);
    }
    else
    {
        var url = Navigation.ValidateUrl(input);
        Ffmpeg.Locate();
        await using var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct);
        var video = await VideoDownloader.DownloadAsync(session,
            new VideoOptions(url, output, Seconds(parse, clipTimeout), Log: context.Log, From: from, To: to, Copy: copy), ct);
        // The end may have been clamped to the recording's length.
        to = TimeSpan.FromSeconds(video.ToSeconds ?? to.TotalSeconds);
        written = TimeSpan.FromSeconds(video.OutSeconds);
    }

    // fromMs/toMs are the range cut (the end clamped to the input); durationMs is the measured
    // length of the file written.
    context.Result(
        new
        {
            ok = true,
            @out = output,
            fromMs = (long)from.TotalMilliseconds,
            toMs = (long)to.TotalMilliseconds,
            durationMs = (long)written.TotalMilliseconds,
            bytes = new FileInfo(output).Length,
        },
        $"Wrote {written:hh\\:mm\\:ss\\.fff} to {output}.",
        humanToStdout: true);
}));
root.Subcommands.Add(clipCommand);

// ---- doc ------------------------------------------------------------------------------------

var docUrl = new Argument<string>("url") { Description = "Address of the Word document (a sharing link or the file's address)." };
var docOut = new Option<string?>("--out")
{
    Description = "Directory to write into. The document gets a folder there: <name>/<name>.md and its pictures in <name>/images/. Default: the current directory.",
};
var docNoComments = new Option<bool>("--no-comments") { Description = "Leave out the comments." };
var docNoImages = new Option<bool>("--no-images") { Description = "Do not save pictures; keep only their descriptions." };
var docInferHeadings = new Option<bool>("--infer-headings")
{
    Description = "Make headings of short paragraphs in large text (16 pt, or 14 pt bold) that use no heading style, as forms and templates often have.",
};
var docSaveCapture = new Option<string?>("--save-capture")
{
    Description = "Diagnostic: also save what the page showed as JSON, to convert again later. Contains the document's content.",
};
var docTimeout = TimeoutOption(600);

var docCommand = new Command("doc",
    "Converts a Word document opened in Word for the web to Markdown, with its pictures, notes and comments.");
docCommand.Arguments.Add(docUrl);
docCommand.Options.Add(docOut);
docCommand.Options.Add(docNoComments);
docCommand.Options.Add(docNoImages);
docCommand.Options.Add(docInferHeadings);
docCommand.Options.Add(docSaveCapture);
docCommand.Options.Add(docTimeout);
docCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = Navigation.ValidateUrl(parse.GetValue(docUrl)!);
    var comments = !parse.GetValue(docNoComments);

    DocumentCapture capture;
    await using (var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct))
    {
        capture = await DocumentReader.ReadAsync(session.Page, new DocumentOptions(url, Seconds(parse, docTimeout), comments, context.Log), ct);
    }

    if (parse.GetValue(docSaveCapture) is { } capturePath)
    {
        var full = Path.GetFullPath(capturePath);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        await File.WriteAllTextAsync(full, System.Text.Json.JsonSerializer.Serialize(capture), new UTF8Encoding(false), ct);
        context.Log($"doc: capture saved to {full}");
    }

    var export = DocumentExporter.Write(capture, parse.GetValue(docOut), new MarkdownOptions(!parse.GetValue(docNoImages), comments, InferHeadings: parse.GetValue(docInferHeadings)));
    var stats = export.Result.Stats;
    if (comments && stats.CommentMarkers < stats.Comments)
    {
        context.Log($"doc: {stats.Comments - stats.CommentMarkers} comments could not be placed in the text; they are listed at the end");
    }

    var warnings = new List<string>();
    if (comments && capture.CommentsRead && stats.CommentStarts > stats.Comments)
    {
        warnings.Add($"The text marks {stats.CommentStarts} comments but the comments pane listed {stats.Comments}; some comments are missing.");
    }

    var completeness = DocumentCompleteness.Check(capture);
    if (completeness.Warning() is { } incomplete) warnings.Add(incomplete);
    foreach (var warning in warnings) context.Log("doc: " + warning);
    if (!completeness.Complete) context.ExitCode = ExitCode.Incomplete;

    context.Result(
        new
        {
            ok = completeness.Complete,
            complete = completeness.Complete,
            expectedWords = completeness.ExpectedWords,
            capturedWords = completeness.CapturedWords,
            incompletePages = completeness.IncompletePages,
            headersAndFootersLeftOut = completeness.HeadersOrFooters,
            warnings,
            @out = export.MarkdownPath,
            folder = export.Folder,
            title = capture.Title,
            mode = capture.Mode,
            pages = capture.PageCount ?? capture.Pages.Count,
            words = capture.WordCount,
            headings = stats.Headings,
            paragraphs = stats.Paragraphs,
            listItems = stats.ListItems,
            tables = stats.Tables,
            images = stats.Images,
            imagesMissing = stats.ImagesMissing,
            links = stats.Links,
            footnotes = stats.Footnotes,
            endnotes = stats.Endnotes,
            comments = comments ? stats.Comments : (int?)null,
            resolvedComments = comments ? stats.ResolvedComments : (int?)null,
        },
        $"Wrote {export.MarkdownPath} ({capture.Pages.Count} pages, {stats.Images} pictures"
        + (comments ? $", {stats.Comments} comment threads" : "") + ")."
        + (completeness.Complete ? "" : " INCOMPLETE: " + completeness.Warning()),
        humanToStdout: true);
}));
root.Subcommands.Add(docCommand);

// ---- probe ----------------------------------------------------------------------------------

var probeUrl = new Argument<string>("url") { Description = "Address of a recording." };
var probeOut = new Option<string?>("--out")
{
    Description = @"Directory for the captures. Default: a new directory under %LOCALAPPDATA%\SharePointMaster\probe.",
};
var probeTimeout = TimeoutOption(120);

var probeCommand = new Command("probe",
    "Diagnostic: records how the transcript pane of a recording is built. The output contains meeting content.");
probeCommand.Arguments.Add(probeUrl);
probeCommand.Options.Add(probeOut);
probeCommand.Options.Add(probeTimeout);
probeCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = Navigation.ValidateUrl(parse.GetValue(probeUrl)!);
    var outDir = Path.GetFullPath(parse.GetValue(probeOut)
        ?? Path.Combine(AppPaths.ProbeRoot, DateTime.Now.ToString("yyyyMMdd-HHmmss")));

    await using var session = await BrowserSession.OpenAsync(new BrowserOptions(context.Headed, Log: context.Log), ct);
    var result = await Probe.RunAsync(session, url, outDir, Seconds(parse, probeTimeout), context.Log, ct);

    var lines = new StringBuilder()
        .AppendLine($"Captures:       {result.Out}")
        .AppendLine($"Sign-in mode:   {result.Mode}")
        .AppendLine($"Signed in:      {YesNo(result.SignedIn)}")
        .AppendLine($"Player loaded:  {YesNo(result.PlayerLoaded)}")
        .AppendLine($"Pane on load:   {result.PaneOnLoad ?? "unknown"}")
        .AppendLine($"Open attempt:   {result.OpenAttempt ?? "none"}")
        .AppendLine($"Pane found:     {YesNo(result.PaneFound)}");
    lines.AppendLine($"Transcript buttons: {result.TranscriptButtons.Count}");
    foreach (var b in result.TranscriptButtons)
    {
        lines.AppendLine($"  <{b.Tag}> role={b.Role ?? "-"} label={b.Label ?? "-"} expanded={b.Expanded ?? "-"} pressed={b.Pressed ?? "-"}"
                         + $" selected={b.Selected ?? "-"} visible={YesNo(b.Visible)} inPane={YesNo(b.InPane)}");
    }

    if (result.SideRail is { } rail) lines.AppendLine($"Side rail:      {rail}");
    if (result.Before is { } before)
    {
        lines.AppendLine($"Rows in DOM:    {before.RowsInDom} of {before.SetSize?.ToString() ?? "?"}"
                         + $" (positions {before.FirstPosition}-{before.LastPosition})");
        if (result.AfterScroll is { } after)
        {
            lines.AppendLine($"After a scroll: {after.RowsInDom} rows (positions {after.FirstPosition}-{after.LastPosition})");
        }

        lines.AppendLine($"Virtualised:    {(result.Virtualised is { } v ? YesNo(v) : "unknown")}");
    }

    lines.AppendLine("Selector matches:");
    foreach (var (name, count) in result.SelectorMatches) lines.AppendLine($"  {name,-17}{count}");
    lines.AppendLine($"Transcript requests: {result.Requests.Count}");
    foreach (var request in result.Requests)
    {
        lines.AppendLine($"  {request.Status} {request.Method} {request.Url}"
                         + (request.File is null ? " (body not available)" : $" -> {request.File}"));
    }

    context.Result(result, lines.ToString().TrimEnd(), humanToStdout: true);
}));
root.Subcommands.Add(probeCommand);

// ---- auth -----------------------------------------------------------------------------------

var authCommand = new Command("auth", "Sign-in: check it, store a session, remove the stored session.");

var statusUrl = new Option<string?>("--url") { Description = "A SharePoint address to test sign-in with." };
var statusTimeout = TimeoutOption(60);
var statusCommand = new Command("status", "Reports the sign-in mode and, with --url, whether sign-in succeeds.");
statusCommand.Options.Add(statusUrl);
statusCommand.Options.Add(statusTimeout);
statusCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = parse.GetValue(statusUrl) is { } given ? Navigation.ValidateUrl(given) : null;
    var status = await AuthService.StatusAsync(url, Seconds(parse, statusTimeout), context.Headed, context.Log, ct);

    var human = new StringBuilder()
        .AppendLine($"Sign-in mode:   {status.Mode}"
                    + (status.StoredProfile ? $" (profile: {AppPaths.StoredProfile})" : " (Windows account, temporary profile)"))
        .Append($"Signed in:      {(status.SignedIn is { } signedIn ? YesNo(signedIn) : "not tested")}");
    if (status.Detail is not null) human.AppendLine().Append(status.Detail);
    context.Result(status, human.ToString(), humanToStdout: true);

    if (status.SignedIn == false) context.ExitCode = ExitCode.AuthRequired;
}));
authCommand.Subcommands.Add(statusCommand);

var loginUrl = new Option<string?>("--url") { Description = "The SharePoint site to sign in to. Default: the Microsoft 365 start page." };
var loginTimeout = TimeoutOption(300);
var loginCommand = new Command("login",
    "Opens a visible Edge window for a person to sign in, and stores the session. Needed only where silent sign-in fails.");
loginCommand.Options.Add(loginUrl);
loginCommand.Options.Add(loginTimeout);
loginCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var url = parse.GetValue(loginUrl) is { } given ? Navigation.ValidateUrl(given) : null;
    Console.Error.WriteLine("Sign in in the Edge window that opens. It closes by itself when sign-in is complete.");
    var result = await AuthService.LoginAsync(url, Seconds(parse, loginTimeout), context.Log, ct);
    context.Result(result, $"Signed in. Session stored in {result.ProfilePath}.", humanToStdout: true);
}));
authCommand.Subcommands.Add(loginCommand);

var logoutCommand = new Command("logout", "Removes the stored session. Later runs use silent sign-in.");
logoutCommand.SetAction((parse, ct) => Run(parse, async context =>
{
    var result = await AuthService.LogoutAsync(ct);
    context.Result(result, result.Removed ? "Stored session removed." : "There was no stored session.", humanToStdout: true);
}));
authCommand.Subcommands.Add(logoutCommand);
root.Subcommands.Add(authCommand);

// ---- run ------------------------------------------------------------------------------------

if (args.Length == 0)
{
    await root.Parse(["--help"]).InvokeAsync();
    return (int)ExitCode.Usage;
}

var parseResult = root.Parse(args);
if (parseResult.Errors.Count > 0)
{
    var message = string.Join(" ", parseResult.Errors.Select(e => e.Message));
    CommandContext.WriteError(parseResult.GetValue(jsonOption), ExitCode.Usage, message);
    if (!parseResult.GetValue(jsonOption)) Console.Error.WriteLine("Run 'spm --help' for usage.");
    return (int)ExitCode.Usage;
}

return await parseResult.InvokeAsync();

// ---- helpers --------------------------------------------------------------------------------

Task<int> Run(ParseResult parse, Func<CommandContext, Task> body) =>
    CommandContext.RunAsync(parse.GetValue(jsonOption), parse.GetValue(verboseOption), parse.GetValue(headedOption), body);

static Option<int> TimeoutOption(int seconds)
{
    var option = new Option<int>("--timeout")
    {
        Description = $"Give up after this many seconds. Default: {seconds}.",
        DefaultValueFactory = _ => seconds,
    };
    option.Validators.Add(result =>
    {
        if (result.GetValueOrDefault<int>() <= 0) result.AddError("--timeout must be a positive number of seconds.");
    });
    return option;
}

static TimeSpan Seconds(ParseResult parse, Option<int> option) => TimeSpan.FromSeconds(parse.GetValue(option));

static string YesNo(bool value) => value ? "yes" : "no";
