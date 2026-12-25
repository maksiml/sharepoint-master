using System.Text.Json;
using SharePointMaster.Core;
using SharePointMaster.Core.Formatting;

namespace SharePointMaster.Cli;

/// <summary>
/// What a command needs to follow the output rules: data on standard output,
/// logs and errors on standard error, JSON on request, and a meaningful exit code.
/// </summary>
public sealed class CommandContext
{
    private CommandContext(bool json, bool verbose, bool headed)
    {
        Json = json;
        Headed = headed;
        Log = verbose ? message => Console.Error.WriteLine(message) : _ => { };
    }

    public bool Json { get; }

    public bool Headed { get; }

    public Action<string> Log { get; }

    public ExitCode ExitCode { get; set; } = ExitCode.Ok;

    /// <summary>
    /// Reports the result of a command: the object as JSON with <c>--json</c>, otherwise the text.
    /// The text goes to standard error unless it is the data the command was asked for.
    /// </summary>
    public void Result(object value, string human, bool humanToStdout = false)
    {
        if (Json)
        {
            Console.Out.WriteLine(JsonSerializer.Serialize(value, TranscriptFormatter.JsonOptions));
        }
        else
        {
            (humanToStdout ? Console.Out : Console.Error).WriteLine(human);
        }
    }

    public static void WriteError(bool json, ExitCode code, string message)
    {
        if (json)
        {
            Console.Out.WriteLine(JsonSerializer.Serialize(
                new { error = new { code = code.Name(), message } }, TranscriptFormatter.JsonOptions));
        }
        else
        {
            Console.Error.WriteLine($"error ({code.Name()}): {message}");
        }
    }

    public static async Task<int> RunAsync(bool json, bool verbose, bool headed, Func<CommandContext, Task> body)
    {
        var context = new CommandContext(json, verbose, headed);
        try
        {
            await body(context);
            return (int)context.ExitCode;
        }
        catch (SpmException ex)
        {
            WriteError(json, ex.Code, ex.Message);
            return (int)ex.Code;
        }
        catch (OperationCanceledException)
        {
            WriteError(json, ExitCode.Error, "Cancelled.");
            return (int)ExitCode.Error;
        }
        catch (TimeoutException ex)
        {
            WriteError(json, ExitCode.Timeout, FirstLine(ex.Message));
            return (int)ExitCode.Timeout;
        }
        catch (Exception ex)
        {
            WriteError(json, ExitCode.Error, FirstLine(ex.Message));
            if (verbose) Console.Error.WriteLine(ex);
            return (int)ExitCode.Error;
        }
    }

    private static string FirstLine(string text)
    {
        var i = text.IndexOf('\n');
        return (i < 0 ? text : text[..i]).Trim();
    }
}
