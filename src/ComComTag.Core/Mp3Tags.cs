using System.Globalization;
using System.Text.RegularExpressions;
using TagLib;
using File = TagLib.File;

namespace ComComTag.Core;

public record CoverImage(byte[] Data, string MimeType);

/// <summary>What's stored in an MP3, in the app's terms. The venue is kept in the title, as "date - show - venue".</summary>
public record Mp3Info(DateOnly? Date, IReadOnlyList<string> Artists, string Show, string Venue, CoverImage? Cover, bool HasTags);

/// <summary>Changes to make to an MP3. Anything left null stays as it is in the file.</summary>
public record TagEdit(DateOnly? Date = null, IReadOnlyList<string>? Artists = null, string? Show = null, string? Venue = null, CoverImage? Cover = null);

public static partial class Mp3Tags
{
    [GeneratedRegex(@"^(?<d>\d{4}-\d{2}-\d{2})(?:\s+-\s*(?<rest>.*))?$", RegexOptions.Singleline)]
    private static partial Regex DatedTitle();

    public static Mp3Info Read(string path)
    {
        using File f = Open(path);
        return Read(f);
    }

    private static Mp3Info Read(File f)
    {
        Tag tag = f.Tag;
        string[] artists = Clean(tag.Performers);
        if (artists.Length == 0) artists = Clean(tag.AlbumArtists);
        string show = tag.Album?.Trim() ?? "";
        string title = tag.Title?.Trim() ?? "";

        DateOnly? date = null;
        string rest = title;
        var m = DatedTitle().Match(title);
        if (m.Success && DateOnly.TryParseExact(m.Groups["d"].Value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d))
        {
            date = d;
            rest = m.Groups["rest"].Value.Trim();
        }
        string venue = "";
        if (show.Length > 0 && rest.TrimEnd(' ', '-') == show.TrimEnd(' ', '-')) venue = "";
        else if (show.Length > 0 && rest.StartsWith(show + " - ", StringComparison.Ordinal)) venue = rest[(show.Length + 3)..].Trim();
        else if (date is not null) venue = rest.Contains(" - ") ? rest[(rest.LastIndexOf(" - ", StringComparison.Ordinal) + 3)..].Trim() : rest;

        // The recording date is only used if it's a full one: a bare year says nothing about the day
        date ??= RecordingDate(f);
        IPicture? pic = tag.Pictures.FirstOrDefault(p => p.Type == PictureType.FrontCover) ?? tag.Pictures.FirstOrDefault();
        CoverImage? cover = pic is { Data.Count: > 0 } ? new CoverImage(pic.Data.Data, pic.MimeType) : null;
        return new Mp3Info(date, artists, show, venue, cover, artists.Length > 0 || show.Length > 0 || title.Length > 0 || cover is not null);
    }

    private static DateOnly? RecordingDate(File f)
    {
        if (f.GetTag(TagTypes.Id3v2, false) is not TagLib.Id3v2.Tag id3) return null;
        string text = id3.GetTextAsString("TDRC") ?? "";
        return text.Length >= 10 && DateOnly.TryParseExact(text[..10], "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;
    }

    /// <summary>Writes the changes and returns what the file holds afterwards.</summary>
    public static Mp3Info Write(string path, TagEdit edit, bool firstArtistIsAlbumArtist)
    {
        using File f = Open(path);
        Mp3Info old = Read(f);
        Tag tag = f.Tag;
        DateOnly? date = edit.Date ?? old.Date;
        string show = (edit.Show ?? old.Show).Trim(), venue = (edit.Venue ?? old.Venue).Trim();

        if (edit.Artists is not null)
        {
            string[] artists = Clean(edit.Artists);
            tag.Performers = artists;
            tag.AlbumArtists = artists.Length > 1 && !firstArtistIsAlbumArtist ? ["Various Artists"] : artists[..Math.Min(1, artists.Length)];
        }
        if (edit.Show is not null) tag.Album = show.Length > 0 ? show : null;
        tag.Title = string.Join(" - ", new[] { date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "", show, venue }.Where(s => s.Length > 0));
        if (edit.Date is { } newDate)
        {
            tag.Year = (uint)newDate.Year;
            if (f.GetTag(TagTypes.Id3v2, true) is TagLib.Id3v2.Tag id3)
                id3.SetTextFrame("TDRC", newDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        }
        if (edit.Cover is not null)
            tag.Pictures = [new Picture(new ByteVector(edit.Cover.Data)) { MimeType = edit.Cover.MimeType, Type = PictureType.FrontCover, Description = "Cover" }];
        Save(f);
        return Read(f);
    }

    /// <summary>Removes every tag, or only the ones this app writes.</summary>
    public static void Clear(string path, bool everything)
    {
        using File f = Open(path);
        if (everything) f.RemoveTags(TagTypes.AllTags);
        else
        {
            f.Tag.Performers = [];
            f.Tag.AlbumArtists = [];
            f.Tag.Title = null;
            f.Tag.Album = null;
            f.Tag.Year = 0;
            f.Tag.Pictures = [];
            (f.GetTag(TagTypes.Id3v2, false) as TagLib.Id3v2.Tag)?.RemoveFrames("TDRC");
        }
        Save(f);
    }

    public static TimeSpan Duration(string path)
    {
        try { return Mp3Length.Measure(path); }
        catch (Exception e) when (IsFileProblem(e)) { return TimeSpan.Zero; }
    }

    /// <summary>Whether an exception is about this one file (missing, locked, not really an MP3) rather than a bug.</summary>
    public static bool IsFileProblem(Exception e) =>
        e is IOException or UnauthorizedAccessException or CorruptFileException or UnsupportedFormatException or ArgumentException or NotSupportedException;

    /// <summary>Why a file couldn't be used, in plain words.</summary>
    public static string Explain(Exception e) => e switch
    {
        FileNotFoundException or DirectoryNotFoundException => "It has been moved or deleted.",
        IOException { HResult: unchecked((int)0x80070020) or unchecked((int)0x80070021) } => "It's open in another app. Close it there and try again.",
        UnauthorizedAccessException => "Windows won't let it be changed. It may be read-only.",
        CorruptFileException or UnsupportedFormatException => "It doesn't seem to be a valid MP3.",
        _ => e.Message,
    };

    private static string[] Clean(IEnumerable<string>? names) =>
        [.. (names ?? []).Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n.Trim()).Distinct()];

    // Virus scanners and Explorer's preview often hold a file for a moment
    private static File Open(string path) => Retry(() => File.Create(path));
    private static void Save(File f) => Retry(() => { f.Save(); return true; });

    private static T Retry<T>(Func<T> action)
    {
        for (int attempt = 1; ; attempt++)
        {
            try { return action(); }
            catch (IOException e) when (attempt < 4 && e is not (FileNotFoundException or DirectoryNotFoundException)) { Thread.Sleep(60 * attempt); }
        }
    }
}
