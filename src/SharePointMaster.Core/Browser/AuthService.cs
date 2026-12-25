using Microsoft.Playwright;

namespace SharePointMaster.Core.Browser;

/// <param name="SignedIn">Null when no address was given to test with.</param>
public sealed record AuthStatus(string Mode, bool StoredProfile, string? Url, bool? SignedIn, string? Detail);

public sealed record LoginResult(bool SignedIn, string ProfilePath, string? Url);

public sealed record LogoutResult(bool Removed, string ProfilePath);

/// <summary>The <c>auth</c> commands.</summary>
public static class AuthService
{
    /// <summary>Where <c>auth login</c> starts when no site is named; it asks for a work account.</summary>
    public const string DefaultLoginUrl = "https://www.office.com/?auth=2";

    public static async Task<AuthStatus> StatusAsync(string? url, TimeSpan timeout, bool headed,
        Action<string> log, CancellationToken ct = default)
    {
        var stored = AppPaths.HasStoredProfile;
        var mode = stored ? "stored" : "silent";
        if (url is null)
        {
            return new AuthStatus(mode, stored, null, null,
                "Give --url with a SharePoint address to test whether sign-in succeeds.");
        }

        await using var session = await BrowserSession.OpenAsync(new BrowserOptions(headed, Log: log), ct);
        try
        {
            await Navigation.GoToAsync(session.Page, url, DateTime.UtcNow + timeout, log, ct);
            return new AuthStatus(mode, stored, url, true, null);
        }
        catch (SpmException ex) when (ex.Code is ExitCode.AuthRequired)
        {
            return new AuthStatus(mode, stored, url, false, ex.Message);
        }
        catch (SpmException ex) when (ex.Code is ExitCode.AccessDenied)
        {
            return new AuthStatus(mode, stored, url, true, ex.Message);
        }
    }

    /// <summary>
    /// Opens a visible Edge window on the stored profile and waits for a person to sign in.
    /// Success is: the browser has left the sign-in pages (and, if a site was named, reached it).
    /// </summary>
    public static async Task<LoginResult> LoginAsync(string? url, TimeSpan timeout, Action<string> log,
        CancellationToken ct = default)
    {
        var target = url ?? DefaultLoginUrl;
        var targetHost = url is null ? null : new Uri(url).Host;
        var signedIn = false;

        await using (var session = await BrowserSession.OpenAsync(new BrowserOptions(Headed: true, ForceStored: true, Log: log), ct))
        {
            var page = session.Page;
            var closed = false;
            page.Close += (_, _) => closed = true;
            session.Context.Close += (_, _) => closed = true;

            try
            {
                await page.GotoAsync(target, new() { WaitUntil = WaitUntilState.Commit, Timeout = 60000 });
            }
            catch (PlaywrightException ex)
            {
                log("login: " + BrowserSession.FirstLine(ex.Message));
            }

            var deadline = DateTime.UtcNow + timeout;
            DateTime? arrivedAt = null;
            while (!closed && DateTime.UtcNow < deadline)
            {
                ct.ThrowIfCancellationRequested();
                var arrived = Navigation.Classify(page.Url) == PageKind.Content
                              && (targetHost is null || string.Equals(new Uri(page.Url).Host, targetHost,
                                  StringComparison.OrdinalIgnoreCase));

                // Sign-in bounces between hosts; count it as done once the page has stayed put.
                arrivedAt = arrived ? arrivedAt ?? DateTime.UtcNow : null;
                if (arrivedAt is not null && DateTime.UtcNow - arrivedAt > TimeSpan.FromSeconds(4))
                {
                    signedIn = true;
                    break;
                }

                await Task.Delay(300, ct);
            }
        }

        if (!signedIn)
        {
            // A profile without a session would make later runs fail instead of trying silent sign-in.
            Logout();
            throw new SpmException(ExitCode.AuthRequired, "Sign-in was not completed; no session was stored.");
        }

        return new LoginResult(true, AppPaths.StoredProfile, url);
    }

    public static async Task<LogoutResult> LogoutAsync(CancellationToken ct = default)
    {
        await using var profileLock = await BrowserSession.AcquireProfileLockAsync(ct);
        return new LogoutResult(Logout(), AppPaths.StoredProfile);
    }

    private static bool Logout()
    {
        if (!Directory.Exists(AppPaths.StoredProfile)) return false;

        for (var attempt = 0; ; attempt++)
        {
            try
            {
                Directory.Delete(AppPaths.StoredProfile, recursive: true);
                return true;
            }
            catch (Exception ex) when (attempt < 10 && ex is IOException or UnauthorizedAccessException)
            {
                Thread.Sleep(300);
            }
        }
    }
}
