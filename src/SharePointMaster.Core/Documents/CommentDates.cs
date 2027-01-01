using System.Globalization;
using System.Text.RegularExpressions;

namespace SharePointMaster.Core.Documents;

/// <summary>Turns the time a comment card shows ("December 21, 2026 at 4:00 AM") into YYYY-MM-DD.</summary>
public static partial class CommentDates
{
    /// <summary>The invariant culture has English month and day names, and exists even without ICU data.</summary>
    private static readonly CultureInfo English = CultureInfo.InvariantCulture;

    [GeneratedRegex(@"^(?<n>\d+)\s+(?<unit>minute|hour|day|week)s?\s+ago$", RegexOptions.IgnoreCase)]
    private static partial Regex Ago();

    /// <summary>The date as YYYY-MM-DD, or the text unchanged when it cannot be read.</summary>
    public static string Normalize(string when, DateTime? today = null)
    {
        var now = today ?? DateTime.Now;
        var text = when.Trim();
        var at = text.IndexOf(" at ", StringComparison.OrdinalIgnoreCase);
        var day = at >= 0 ? text[..at].Trim() : text;

        if (day.Equals("Today", StringComparison.OrdinalIgnoreCase) || Regex.IsMatch(day, @"^(just now|now)$", RegexOptions.IgnoreCase))
            return Format(now);
        if (day.Equals("Yesterday", StringComparison.OrdinalIgnoreCase)) return Format(now.AddDays(-1));

        if (Ago().Match(day) is { Success: true } ago)
        {
            var n = int.Parse(ago.Groups["n"].Value, CultureInfo.InvariantCulture);
            var unit = ago.Groups["unit"].Value.ToLowerInvariant();
            return Format(unit switch
            {
                "minute" => now.AddMinutes(-n),
                "hour" => now.AddHours(-n),
                "day" => now.AddDays(-n),
                _ => now.AddDays(-7 * n),
            });
        }

        string[] withYear = ["MMMM d, yyyy", "MMM d, yyyy", "M/d/yyyy", "yyyy-MM-dd", "d MMMM yyyy", "dddd, MMMM d, yyyy"];
        if (DateTime.TryParseExact(day, withYear, English, DateTimeStyles.AllowWhiteSpaces, out var full)) return Format(full);

        string[] noYear = ["MMMM d", "MMM d", "M/d"];
        if (DateTime.TryParseExact(day, noYear, English, DateTimeStyles.AllowWhiteSpaces, out var partial))
        {
            var date = new DateTime(now.Year, partial.Month, partial.Day);
            if (date > now.Date) date = date.AddYears(-1);
            return Format(date);
        }

        // A weekday name: the most recent such day.
        if (Enum.TryParse<DayOfWeek>(day, ignoreCase: true, out var weekday))
        {
            var back = ((int)now.DayOfWeek - (int)weekday + 7) % 7;
            return Format(now.AddDays(-back));
        }

        return text;
    }

    private static string Format(DateTime date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
}
