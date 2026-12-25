namespace SharePointMaster.Core;

/// <summary>Locations of data the utility keeps on the machine. All are outside any repository.</summary>
public static class AppPaths
{
    public static string Root { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SharePointMaster");

    /// <summary>Browser profile of the stored session. Exists only after <c>auth login</c>.</summary>
    public static string StoredProfile => Path.Combine(Root, "profile");

    public static string ProfileLock => Path.Combine(Root, "profile.lock");

    public static string ProbeRoot => Path.Combine(Root, "probe");

    public static bool HasStoredProfile =>
        Directory.Exists(StoredProfile) && Directory.EnumerateFileSystemEntries(StoredProfile).Any();
}
