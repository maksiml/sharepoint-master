using Microsoft.Playwright;

namespace SharePointMaster.Core.Browser;

public enum SessionMode
{
    /// <summary>Temporary profile; Edge signs in with the Windows account.</summary>
    Silent,

    /// <summary>The profile kept by <c>auth login</c>.</summary>
    Stored,
}

public sealed record BrowserOptions(bool Headed = false, bool ForceStored = false, Action<string>? Log = null);

/// <summary>
/// One Edge instance with one page. Never uses the user's everyday Edge profile.
/// </summary>
public sealed class BrowserSession : IAsyncDisposable
{
    private static readonly TimeSpan LockWait = TimeSpan.FromSeconds(30);

    private readonly IPlaywright _playwright;
    private readonly IBrowserContext _context;
    private readonly string _profileDir;
    private readonly FileStream? _lock;

    private BrowserSession(IPlaywright playwright, IBrowserContext context, IPage page,
        SessionMode mode, string profileDir, FileStream? profileLock)
    {
        _playwright = playwright;
        _context = context;
        Page = page;
        Mode = mode;
        _profileDir = profileDir;
        _lock = profileLock;
    }

    public IPage Page { get; }

    public IBrowserContext Context => _context;

    public SessionMode Mode { get; }

    public static async Task<BrowserSession> OpenAsync(BrowserOptions options, CancellationToken ct = default)
    {
        var log = options.Log ?? (_ => { });
        var mode = options.ForceStored || AppPaths.HasStoredProfile ? SessionMode.Stored : SessionMode.Silent;

        FileStream? profileLock = null;
        string profileDir;
        if (mode == SessionMode.Stored)
        {
            profileLock = await AcquireProfileLockAsync(ct);
            profileDir = AppPaths.StoredProfile;
            Directory.CreateDirectory(profileDir);
        }
        else
        {
            profileDir = Path.Combine(Path.GetTempPath(), "spm-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(profileDir);
        }

        log($"sign-in mode: {mode.ToString().ToLowerInvariant()}; profile: {profileDir}");

        IPlaywright? playwright = null;
        try
        {
            playwright = await Playwright.CreateAsync();
            var context = await playwright.Chromium.LaunchPersistentContextAsync(profileDir, new()
            {
                Channel = "msedge",
                Headless = !options.Headed,
                ViewportSize = new ViewportSize { Width = 1400, Height = 900 },
            });
            var page = context.Pages.Count > 0 ? context.Pages[0] : await context.NewPageAsync();
            return new BrowserSession(playwright, context, page, mode, profileDir, profileLock);
        }
        catch (Exception ex)
        {
            playwright?.Dispose();
            if (mode == SessionMode.Silent) TryDelete(profileDir);
            profileLock?.Dispose();
            throw new SpmException(ExitCode.Error,
                "Could not start Microsoft Edge: " + FirstLine(ex.Message), ex);
        }
    }

    /// <summary>Takes the lock on the stored profile without starting a browser.</summary>
    public static async Task<FileStream> AcquireProfileLockAsync(CancellationToken ct = default)
    {
        Directory.CreateDirectory(AppPaths.Root);
        var deadline = DateTime.UtcNow + LockWait;
        while (true)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                return new FileStream(AppPaths.ProfileLock, FileMode.OpenOrCreate, FileAccess.ReadWrite,
                    FileShare.None, 1, FileOptions.DeleteOnClose);
            }
            catch (IOException) when (DateTime.UtcNow < deadline)
            {
                await Task.Delay(500, ct);
            }
            catch (IOException ex)
            {
                throw new SpmException(ExitCode.Busy,
                    "Another spm process is using the stored browser profile.", ex);
            }
        }
    }

    public async ValueTask DisposeAsync()
    {
        try { await _context.CloseAsync(); } catch (PlaywrightException) { }
        _playwright.Dispose();
        if (Mode == SessionMode.Silent) TryDelete(_profileDir);
        _lock?.Dispose();
    }

    private static void TryDelete(string dir)
    {
        // Edge may hold files for a moment after it exits.
        for (var attempt = 0; attempt < 10; attempt++)
        {
            try
            {
                if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true);
                return;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Thread.Sleep(300);
            }
        }
    }

    internal static string FirstLine(string text)
    {
        var i = text.IndexOf('\n');
        return (i < 0 ? text : text[..i]).Trim();
    }
}
