namespace SharePointMaster.Core.Model;

/// <summary>A transcript of one recording.</summary>
/// <param name="Strategy">How it was read: <c>dom</c> or <c>network</c>.</param>
public sealed record Transcript(
    string SourceUrl,
    string? Title,
    string? Language,
    string Strategy,
    IReadOnlyList<TranscriptEntry> Entries);

/// <summary>One spoken entry.</summary>
/// <param name="End">Absent when the source shows no end time (the transcript pane).</param>
public sealed record TranscriptEntry(
    string? Id,
    string? Speaker,
    TimeSpan Start,
    TimeSpan? End,
    string Text);
