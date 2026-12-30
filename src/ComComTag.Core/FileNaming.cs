using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace ComComTag.Core;

/// <summary>The values a filename can be built from. Empty values are left out of the name.</summary>
public record NameParts(DateOnly? Date = null, string Artist = "", string Show = "", string Venue = "", string Track = "");

/// <summary>Builds filenames from a pattern such as "{Date} - {Artist} - {Show} - {Location}", and reads them back.</summary>
public static partial class FileNaming
{
    public const string DefaultPattern = "{Date} - {Artist} - {Show} - {Location}";
    public const string DefaultDateFormat = "yyyy-MM-dd";
    private const int MaxLength = 200; // NTFS allows 255; this leaves room for the extension and " (2)"

    public static readonly string[] DateFormats =
    [
        "yyyy-MM-dd", "dd-MM-yyyy", "yyyy.MM.dd", "dd.MM.yyyy", "yyyy_MM_dd", "dd_MM_yyyy", "dd-MMM-yyyy", "dd-MMM-yy", "yyyyMMdd",
    ];

    // Marks the places where a value was missing (Gap), and the edges of real values (Open/Close), so
    // that tidying up separators never touches the punctuation inside a value.
    private const char Gap = '\uE001', Open = '\uE002', Close = '\uE003';

    [GeneratedRegex(@"\{(Date|Artist|Show|Location|Venue|Track)\}", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex Placeholder();
    [GeneratedRegex("\uE001[\\s\\-_.,+–—]*\uE001")]
    private static partial Regex AdjacentGaps();
    [GeneratedRegex("[(\\[{]\\s*\uE001\\s*[)\\]}]")]
    private static partial Regex BracketedGap();
    [GeneratedRegex("(?<l>[\\s\\-_.,+–—]*)\uE001(?<r>[\\s\\-_.,+–—]*)")]
    private static partial Regex GapWithSeparators();
    [GeneratedRegex(@"\s+")]
    private static partial Regex Spaces();
    [GeneratedRegex(@"\s*-\s*-\s*")]
    private static partial Regex DoubleDash();
    [GeneratedRegex(@"^(CON|PRN|AUX|NUL|COM\d|LPT\d)(\.|$)", RegexOptions.IgnoreCase)]
    private static partial Regex ReservedName();
    [GeneratedRegex(@"\((?<inner>[^()]+)\)$")]
    private static partial Regex TrailingBrackets();
    [GeneratedRegex(@"Voice\s+(?<d>\d{6})_", RegexOptions.IgnoreCase)]
    private static partial Regex VoiceRecorder();

    /// <summary>Makes a value safe to use in a Windows filename, keeping it as readable as possible.</summary>
    public static string Sanitize(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "";
        string s = value.Trim()
            .Replace(" : ", " - ").Replace(": ", " - ").Replace(':', '-')
            .Replace('/', '-').Replace('\\', '-').Replace('|', '-')
            .Replace('"', '\'').Replace('<', '[').Replace('>', ']').Replace('&', '+');
        var sb = new StringBuilder(s.Length);
        foreach (char c in s)
        {
            if (c is '?' or '*' or Gap or Open or Close) continue;
            sb.Append(char.IsControl(c) ? ' ' : c);
        }
        s = Spaces().Replace(sb.ToString(), " ").Trim();
        return DoubleDash().Replace(s, " - ").Trim();
    }

    public static string FormatDate(DateOnly date, string? format)
    {
        try { return date.ToString(string.IsNullOrWhiteSpace(format) ? DefaultDateFormat : format, CultureInfo.InvariantCulture); }
        catch (FormatException) { return date.ToString(DefaultDateFormat, CultureInfo.InvariantCulture); }
    }

    /// <summary>Returns a filename without its extension, or "" if there was nothing to build it from.</summary>
    public static string Format(string? pattern, string? dateFormat, NameParts parts)
    {
        if (string.IsNullOrWhiteSpace(pattern)) pattern = DefaultPattern;
        if (parts.Track.Length > 0 && !pattern.Contains("{track}", StringComparison.OrdinalIgnoreCase)) pattern += " ({Track})";

        bool any = false;
        // Literal text in the pattern can hold characters Windows doesn't allow, so clean that too
        var sb = new StringBuilder();
        int last = 0;
        foreach (Match m in Placeholder().Matches(pattern))
        {
            sb.Append(CleanLiteral(pattern[last..m.Index]));
            last = m.Index + m.Length;
            string name = m.Groups[1].Value;
            string value = Sanitize(name.ToLowerInvariant() switch
            {
                "date" => parts.Date is { } d ? FormatDate(d, dateFormat) : "",
                "artist" => parts.Artist,
                "show" => parts.Show,
                "location" or "venue" => parts.Venue,
                _ => parts.Track,
            });
            if (value.Length == 0) { sb.Append(Gap); continue; }
            any = true;
            if (name == name.ToUpperInvariant()) value = value.ToUpperInvariant();
            else if (name == name.ToLowerInvariant()) value = value.ToLowerInvariant();
            sb.Append(Open).Append(value).Append(Close);
        }
        sb.Append(CleanLiteral(pattern[last..]));
        if (!any) return "";

        string s = sb.ToString();
        for (string before = ""; before != s;)
        {
            before = s;
            s = AdjacentGaps().Replace(s, Gap.ToString());
            s = BracketedGap().Replace(s, Gap.ToString());
        }
        s = GapWithSeparators().Replace(s, m =>
        {
            char prev = m.Index == 0 ? '\0' : s[m.Index - 1];
            int end = m.Index + m.Length;
            char next = end == s.Length ? '\0' : s[end];
            if (prev is '\0' or '(' or '[' || next is '\0' or ')' or ']') return "";
            string l = m.Groups["l"].Value, r = m.Groups["r"].Value;
            if (next is '(' or '[') return r;
            return r.Length > l.Length ? r : l;
        });
        s = s.Replace(Open.ToString(), "").Replace(Close.ToString(), "");
        return CleanName(s);
    }

    private static string CleanLiteral(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (char c in s)
        {
            if (c is ':' or '/' or '\\' or '|') sb.Append('-');
            else if (c is '"') sb.Append('\'');
            else if (c is '<' or '>' or '?' or '*' or Gap or Open or Close || char.IsControl(c)) continue;
            else sb.Append(c);
        }
        return sb.ToString();
    }

    private static string CleanName(string s)
    {
        s = Spaces().Replace(s, " ").Trim();
        if (s.Length > MaxLength) s = s[..(char.IsHighSurrogate(s[MaxLength - 1]) ? MaxLength - 1 : MaxLength)];
        s = s.TrimEnd(' ', '.'); // Windows silently drops these, so the file wouldn't be found again
        return ReservedName().IsMatch(s) ? "_" + s : s;
    }

    /// <summary>"A", "A and B", "A, B, and C", or "A and friends" once there are enough names to group.</summary>
    public static string JoinArtists(IReadOnlyList<string> artists, bool group, int groupFrom, string? groupText)
    {
        if (artists.Count == 0) return "";
        if (artists.Count == 1) return artists[0];
        if (group && artists.Count >= Math.Max(2, groupFrom))
            return $"{artists[0]} {(string.IsNullOrWhiteSpace(groupText) ? "and friends" : groupText.Trim())}";
        if (artists.Count == 2) return $"{artists[0]} and {artists[1]}";
        return string.Join(", ", artists.Take(artists.Count - 1)) + ", and " + artists[^1];
    }

    /// <summary>Works out date, artist, show and venue from a filename. Returns null if it doesn't look like one of ours.</summary>
    public static NameParts? Parse(string fileName, string? pattern, string? dateFormat)
    {
        string name = Path.GetFileNameWithoutExtension(fileName).Trim();
        if (name.Length == 0) return null;
        if (string.IsNullOrWhiteSpace(pattern)) pattern = DefaultPattern;
        if (string.IsNullOrWhiteSpace(dateFormat)) dateFormat = DefaultDateFormat;

        if (MatchPattern(name, pattern, dateFormat) is { } exact) return exact;

        if (VoiceRecorder().Match(name) is { Success: true } v &&
            DateOnly.TryParseExact(v.Groups["d"].Value, "yyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var voiceDate))
            return new NameParts(voiceDate);

        string[] p = name.Split(" - ", StringSplitOptions.TrimEntries);
        if (p.Length < 3) return null;
        string track = "";
        if (TrailingBrackets().Match(p[^1]) is { Success: true, Index: > 0 } t)
        {
            track = t.Groups["inner"].Value.Trim();
            p[^1] = p[^1][..t.Index].Trim();
        }
        if (TryParseDate(p[0], dateFormat, out var date))
            return p.Length == 3
                ? new NameParts(date, p[1], "", p[2], track)
                : new NameParts(date, p[1], p[2], string.Join(" - ", p[3..]), track);
        return p.Length == 3 && !p[0].All(char.IsDigit) ? new NameParts(null, p[0], p[1], p[2], track) : null;
    }

    private static NameParts? MatchPattern(string name, string pattern, string dateFormat)
    {
        var sb = new StringBuilder("^");
        var seen = new HashSet<string>();
        int last = 0;
        foreach (Match m in Placeholder().Matches(pattern))
        {
            sb.Append(Regex.Escape(CleanLiteral(pattern[last..m.Index])));
            last = m.Index + m.Length;
            string field = m.Groups[1].Value.ToLowerInvariant();
            if (field == "location") field = "venue";
            if (!seen.Add(field)) sb.Append($@"\k<{field}>");
            else sb.Append($"(?<{field}>{(field == "date" ? DateRegex(dateFormat) : ".+?")})");
        }
        sb.Append(Regex.Escape(CleanLiteral(pattern[last..])));
        if (seen.Count == 0) return null;
        if (!seen.Contains("track")) sb.Append(@"(?:\s*\((?<track>[^()]+)\))?");
        sb.Append('$');

        Match r;
        try { r = Regex.Match(name, sb.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1)); }
        catch (RegexMatchTimeoutException) { return null; }
        if (!r.Success) return null;
        DateOnly? date = null;
        if (r.Groups["date"].Success)
        {
            if (!TryParseDate(r.Groups["date"].Value, dateFormat, out var d)) return null;
            date = d;
        }
        string G(string g) => r.Groups[g].Success ? r.Groups[g].Value.Trim() : "";
        return new NameParts(date, G("artist"), G("show"), G("venue"), G("track"));
    }

    private static string DateRegex(string format) =>
        Regex.Replace(Regex.Escape(format), "y+|M+|d+", m => m.Value.Length switch
        {
            >= 3 when m.Value[0] == 'M' => @"\p{L}+",
            var n => $@"\d{{{n}}}",
        });

    /// <summary>Reads a date in the chosen format or any other the app writes. Never guesses using the PC's regional settings.</summary>
    public static bool TryParseDate(string text, string? preferred, out DateOnly date)
    {
        IEnumerable<string> formats = string.IsNullOrWhiteSpace(preferred) ? DateFormats : DateFormats.Prepend(preferred);
        foreach (string f in formats)
            if (DateOnly.TryParseExact(text.Trim(), f, CultureInfo.InvariantCulture, DateTimeStyles.None, out date)) return true;
        date = default;
        return false;
    }

    /// <summary>
    /// What tells this file apart from the others in a batch: the text in brackets at the end of its name, or its
    /// whole name if it hasn't been renamed yet. "" if it is already in the pattern and carries no track label.
    /// </summary>
    public static string TrackLabel(string fileName, string? pattern, string? dateFormat)
    {
        string name = Path.GetFileNameWithoutExtension(fileName).Trim();
        if (TrailingBrackets().Match(name) is { Success: true } m) return m.Groups["inner"].Value.Trim();
        return Parse(fileName, pattern, dateFormat) is { Artist.Length: > 0 } ? "" : name;
    }
}
