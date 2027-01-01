namespace SharePointMaster.Core;

/// <summary>Process exit codes. The numbers are part of the command line contract.</summary>
public enum ExitCode
{
    Ok = 0,
    Error = 1,
    Usage = 2,
    AuthRequired = 3,
    AccessDenied = 4,
    NoTranscript = 5,
    Timeout = 6,
    Busy = 7,
    DependencyMissing = 8,

    /// <summary>The output was written, but the document was not read completely.</summary>
    Incomplete = 9,
}

public static class ExitCodeExtensions
{
    /// <summary>The stable name used in JSON error objects.</summary>
    public static string Name(this ExitCode code) => code switch
    {
        ExitCode.Ok => "ok",
        ExitCode.Usage => "usage",
        ExitCode.AuthRequired => "auth_required",
        ExitCode.AccessDenied => "access_denied",
        ExitCode.NoTranscript => "no_transcript",
        ExitCode.Timeout => "timeout",
        ExitCode.Busy => "busy",
        ExitCode.DependencyMissing => "dependency_missing",
        ExitCode.Incomplete => "incomplete",
        _ => "error",
    };
}

/// <summary>A failure that maps to a specific exit code.</summary>
public sealed class SpmException(ExitCode code, string message, Exception? inner = null)
    : Exception(message, inner)
{
    public ExitCode Code { get; } = code;
}
