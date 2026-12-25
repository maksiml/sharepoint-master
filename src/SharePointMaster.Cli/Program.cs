using System.CommandLine;
using System.Text;
using SharePointMaster.Cli;
using SharePointMaster.Core;
using SharePointMaster.Core.Browser;
using SharePointMaster.Core.Diagnostics;
using SharePointMaster.Core.Extraction;
using SharePointMaster.Core.Formatting;
using SharePointMaster.Core.Media;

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
            bytes = result.Bytes,
            videoFragments = result.VideoFragments,
            audioFragments = result.AudioFragments,
        },
        $"Wrote {result.Bytes:N0} bytes ({TimeSpan.FromSeconds(result.DurationSeconds):hh\\:mm\\:ss}) to {result.Out}.",
        humanToStdout: true);
}));
root.Subcommands.Add(videoCommand);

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
        .AppendLine($"Pane found:     {YesNo(result.PaneFound)}");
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
