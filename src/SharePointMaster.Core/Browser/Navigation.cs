using Microsoft.Playwright;

namespace SharePointMaster.Core.Browser;

public enum PageKind
{
    Content,
    SignIn,
    AccessDenied,
    Blank,
}

/// <summary>Navigation with the sign-in and access checks every command needs.</summary>
public static class Navigation
{
    /// <summary>
    /// How long the browser may sit on a sign-in page before sign-in counts as needing a person.
    /// Silent sign-in passes through in a second or two.
    /// </summary>
    public static readonly TimeSpan SignInGrace = TimeSpan.FromSeconds(12);

    private static readonly string[] SignInHosts =
    [
        "login.microsoftonline.com",
        "login.microsoftonline.us",
        "login.partner.microsoftonline.cn",
        "login.windows.net",
        "login.live.com",
        "login.microsoft.com",
    ];

    public static PageKind Classify(string? url)
    {
        if (string.IsNullOrEmpty(url) || !Uri.TryCreate(url, UriKind.Absolute, out var uri)
            || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
        {
            return PageKind.Blank;
        }

        var host = uri.Host.ToLowerInvariant();
        if (SignInHosts.Contains(host) || host.StartsWith("login.", StringComparison.Ordinal))
        {
            return PageKind.SignIn;
        }

        return uri.AbsolutePath.Contains("AccessDenied.aspx", StringComparison.OrdinalIgnoreCase)
            ? PageKind.AccessDenied
            : PageKind.Content;
    }

    /// <summary>Checks that the argument is an address a browser can open.</summary>
    public static string ValidateUrl(string url)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri)
            || (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp))
        {
            throw new SpmException(ExitCode.Usage, $"Not a web address: {url}");
        }

        return uri.AbsoluteUri;
    }

    /// <summary>
    /// Opens the address and waits until the browser has left the sign-in pages.
    /// Throws <see cref="ExitCode.AuthRequired"/>, <see cref="ExitCode.AccessDenied"/> or
    /// <see cref="ExitCode.Timeout"/>.
    /// </summary>
    public static async Task GoToAsync(IPage page, string url, DateTime deadlineUtc, Action<string> log,
        CancellationToken ct = default)
    {
        log($"opening {url}");
        try
        {
            await page.GotoAsync(url, new()
            {
                WaitUntil = WaitUntilState.DOMContentLoaded,
                Timeout = RemainingMs(deadlineUtc),
            });
        }
        catch (TimeoutException ex)
        {
            throw new SpmException(ExitCode.Timeout, "The page did not load in time.", ex);
        }
        catch (PlaywrightException ex)
        {
            throw new SpmException(ExitCode.Error, "Could not open the page: " + BrowserSession.FirstLine(ex.Message), ex);
        }

        DateTime? onSignInSince = null;
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            switch (Classify(page.Url))
            {
                case PageKind.Content:
                    log($"arrived at {new Uri(page.Url).Host}");
                    return;
                case PageKind.AccessDenied:
                    throw AccessDenied();
                case PageKind.SignIn:
                    onSignInSince ??= DateTime.UtcNow;
                    if (DateTime.UtcNow - onSignInSince > SignInGrace) throw AuthRequired();
                    break;
            }

            if (DateTime.UtcNow > deadlineUtc)
            {
                throw onSignInSince is null
                    ? new SpmException(ExitCode.Timeout, "The page did not load in time.")
                    : AuthRequired();
            }

            await Task.Delay(250, ct);
        }
    }

    /// <summary>Throws if the page has since moved to a sign-in or access-denied page.</summary>
    public static void ThrowIfBlocked(IPage page)
    {
        switch (Classify(page.Url))
        {
            case PageKind.SignIn: throw AuthRequired();
            case PageKind.AccessDenied: throw AccessDenied();
        }
    }

    public static SpmException AuthRequired() => new(ExitCode.AuthRequired,
        "Sign-in is required and could not be completed silently. Run: spm auth login");

    public static SpmException AccessDenied() => new(ExitCode.AccessDenied,
        "The signed-in user does not have access to this address.");

    internal static float RemainingMs(DateTime deadlineUtc) =>
        (float)Math.Max(1000, (deadlineUtc - DateTime.UtcNow).TotalMilliseconds);
}
