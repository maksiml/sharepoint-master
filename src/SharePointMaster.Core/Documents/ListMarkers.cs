using System.Text.RegularExpressions;

namespace SharePointMaster.Core.Documents;

/// <summary>Reads the number from an ordered list marker such as "3.", "c)", "(iv)".</summary>
public static partial class ListMarkers
{
    [GeneratedRegex(@"^\(?(?<n>\d+|[A-Za-z]+)[.)]$")]
    private static partial Regex Ordered();

    [GeneratedRegex("^[ivxlcdm]+$", RegexOptions.IgnoreCase)]
    private static partial Regex RomanLetters();

    /// <summary>
    /// The marker's number, or null for a bullet. A single letter that is also a roman numeral
    /// (i, v, x) counts as roman unless <paramref name="previous"/>, the number of the item before it
    /// at the same level, shows the list counts in letters.
    /// </summary>
    public static int? Number(string marker, int? previous = null, bool previousWasLetter = false)
    {
        var match = Ordered().Match(marker.Trim());
        if (!match.Success) return null;
        var n = match.Groups["n"].Value;
        if (char.IsDigit(n[0])) return int.TryParse(n, out var value) ? value : null;

        var letter = n.Length == 1 ? char.ToLowerInvariant(n[0]) - 'a' + 1 : (int?)null;
        if (RomanLetters().IsMatch(n))
        {
            var roman = Roman(n);
            if (letter is { } l && previousWasLetter && previous == l - 1) return l;
            if (n.Length > 1 || "ivx".Contains(char.ToLowerInvariant(n[0])) || letter is null) return roman;
            return letter;
        }

        return letter;
    }

    /// <summary>Whether the marker counts in letters (a, b, c) rather than digits or roman numerals.</summary>
    public static bool IsLetter(string marker, int? number)
    {
        var match = Ordered().Match(marker.Trim());
        if (!match.Success || number is null) return false;
        var n = match.Groups["n"].Value;
        return n.Length == 1 && char.IsLetter(n[0]) && char.ToLowerInvariant(n[0]) - 'a' + 1 == number;
    }

    private static int Roman(string text)
    {
        static int Value(char c) => char.ToLowerInvariant(c) switch
        {
            'i' => 1, 'v' => 5, 'x' => 10, 'l' => 50, 'c' => 100, 'd' => 500, 'm' => 1000, _ => 0,
        };

        var total = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var v = Value(text[i]);
            if (i + 1 < text.Length && Value(text[i + 1]) > v) total -= v;
            else total += v;
        }

        return total;
    }
}
