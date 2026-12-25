using System.Globalization;
using System.Text.RegularExpressions;
using SharePointMaster.Core.Model;

namespace SharePointMaster.Core.Extraction;

/// <summary>One row as read from the transcript pane.</summary>
public sealed record PaneRow(
    string? Id,
    int? Position,
    int? SetSize,
    bool IsSpeech,
    string? Text,
    string? Label,
    string? Speaker,
    string? Time);

/// <summary>What one look at the pane returned.</summary>
public sealed record PaneSnapshot(
    IReadOnlyList<PaneRow> Rows,
    double ScrollTop,
    double ClientHeight,
    double ScrollHeight)
{
    public bool AtBottom => ScrollTop + ClientHeight >= ScrollHeight - 2;
}

/// <summary>Reads the times the pane shows.</summary>
public static partial class PaneTime
{
    [GeneratedRegex(@"^(?<speaker>.*?)\s*(?:(?<h>\d+)\s+hours?)?\s*(?:(?<m>\d+)\s+minutes?)?\s*(?:(?<s>\d+)\s+seconds?)?\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LabelPattern();

    /// <summary>
    /// Parses the label of an entry, such as "Anna Example 1 hour 2 minutes 3 seconds".
    /// The page leaves out parts that are zero: "Anna Example 5 minutes" is 0:05:00.
    /// The label is in the language of the page; only English is understood.
    /// </summary>
    public static bool TryParseLabel(string? label, out string? speaker, out TimeSpan time)
    {
        speaker = null;
        time = default;
        if (string.IsNullOrWhiteSpace(label)) return false;

        var match = LabelPattern().Match(label.Trim());
        if (!match.Success) return false;
        if (!match.Groups["h"].Success && !match.Groups["m"].Success && !match.Groups["s"].Success) return false;

        time = new TimeSpan(Int(match, "h"), Int(match, "m"), Int(match, "s"));
        var name = match.Groups["speaker"].Value.Trim();
        speaker = name.Length == 0 ? null : name;
        return true;

        static int Int(Match m, string group) =>
            m.Groups[group].Success ? int.Parse(m.Groups[group].Value, CultureInfo.InvariantCulture) : 0;
    }

    /// <summary>Parses a clock time as shown in a speaker header: "0:23" or "1:02:03".</summary>
    public static bool TryParseClock(string? text, out TimeSpan time)
    {
        time = default;
        if (string.IsNullOrWhiteSpace(text)) return false;

        var parts = text.Trim().Split(':');
        if (parts.Length is < 2 or > 3) return false;

        var numbers = new int[parts.Length];
        for (var i = 0; i < parts.Length; i++)
        {
            if (!int.TryParse(parts[i], NumberStyles.None, CultureInfo.InvariantCulture, out numbers[i])) return false;
        }

        time = parts.Length == 3
            ? new TimeSpan(numbers[0], numbers[1], numbers[2])
            : new TimeSpan(0, numbers[0], numbers[1]);
        return true;
    }
}

/// <summary>
/// Collects the rows seen while scrolling. Scroll steps overlap, so the same row arrives several times.
/// </summary>
public sealed class ScrollMerger
{
    private readonly Dictionary<string, PaneRow> _rows = [];

    /// <summary>Number of rows in the whole list, as the page states it; null if it does not.</summary>
    public int? ExpectedRows { get; private set; }

    public int SeenRows => _rows.Count;

    /// <summary>True once every row of the list has been seen.</summary>
    public bool IsComplete => ExpectedRows is { } expected && SeenRows >= expected;

    /// <summary>Adds the rows of one snapshot. Returns how many were new.</summary>
    public int Add(IEnumerable<PaneRow> rows)
    {
        var added = 0;
        foreach (var row in rows)
        {
            if (row.SetSize is { } size && size > (ExpectedRows ?? 0)) ExpectedRows = size;
            if (_rows.TryAdd(KeyOf(row), row)) added++;
        }

        return added;
    }

    /// <summary>The spoken entries in list order. Rows that are not speech are left out.</summary>
    public IReadOnlyList<TranscriptEntry> Build()
    {
        // Rows without a position keep the order in which they were first seen.
        var ordered = _rows.Values
            .Select((row, index) => (row, index))
            .OrderBy(x => x.row.Position ?? int.MaxValue)
            .ThenBy(x => x.index)
            .Select(x => x.row);

        var entries = new List<TranscriptEntry>();
        string? currentSpeaker = null;
        var currentTime = TimeSpan.Zero;

        foreach (var row in ordered)
        {
            var headerSpeaker = Clean(row.Speaker);
            if (headerSpeaker is not null) currentSpeaker = headerSpeaker;

            if (PaneTime.TryParseLabel(row.Label, out var labelSpeaker, out var labelTime))
            {
                currentTime = labelTime;
                if (row.IsSpeech && labelSpeaker is not null) currentSpeaker = labelSpeaker;
            }
            else if (PaneTime.TryParseClock(row.Time, out var clock))
            {
                currentTime = clock;
            }

            if (!row.IsSpeech) continue;

            var text = Clean(row.Text);
            if (text is null) continue;

            entries.Add(new TranscriptEntry(row.Id, currentSpeaker, currentTime, null, text));
        }

        return entries;
    }

    private static string KeyOf(PaneRow row) =>
        row.Position is { } position ? "p:" + position.ToString(CultureInfo.InvariantCulture)
        : row.Id is { Length: > 0 } id ? "i:" + id
        : "t:" + row.Label + "|" + row.Time + "|" + row.Text;

    private static string? Clean(string? value)
    {
        if (value is null) return null;
        var text = Regex.Replace(value, @"\s+", " ").Trim();
        return text.Length == 0 ? null : text;
    }
}
