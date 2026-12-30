using System.Globalization;
using ComComTag.Core;

namespace ComComTag.Tests;

public class FileNamingTests
{
    private const string P = FileNaming.DefaultPattern, D = FileNaming.DefaultDateFormat;
    private static readonly DateOnly Day = new(2024, 3, 9);

    [Theory]
    [InlineData("Ann", "Live", "The Club, Leeds", "", "2024-03-09 - Ann - Live - The Club, Leeds")]
    [InlineData("Ann", "", "The Club", "", "2024-03-09 - Ann - The Club")]
    [InlineData("Ann", "Live", "", "", "2024-03-09 - Ann - Live")]
    [InlineData("", "", "The Club", "01", "2024-03-09 - The Club (01)")]
    [InlineData("Ann", "Wait... What", "St. Mary's", "", "2024-03-09 - Ann - Wait... What - St. Mary's")]
    [InlineData("Ann", "Up - Down", "X", "", "2024-03-09 - Ann - Up - Down - X")]
    [InlineData("{Show}", "$1 $& Night", "X", "", "2024-03-09 - {Show} - $1 $+ Night - X")] // values aren't treated as patterns
    [InlineData("AC/DC", "Who? What: *Me*", "A\\B|\"C\" <D> & E", "", "2024-03-09 - AC-DC - Who What - Me - A-B-'C' [D] + E")]
    [InlineData("Ann", "Live", "The End...", "", "2024-03-09 - Ann - Live - The End")] // Windows drops trailing dots
    public void Formats(string artist, string show, string venue, string track, string expected) =>
        Assert.Equal(expected, FileNaming.Format(P, D, new(Day, artist, show, venue, track)));

    [Theory]
    [InlineData("{ARTIST}_{show}", "ANN_live")]
    [InlineData("{Location} ({Track}) - {Artist}", "Ann")]
    [InlineData("[{Date}] {Artist}", "[2024-03-09] Ann")]
    [InlineData("{Artist} ({Location}, {Track})", "Ann")]
    [InlineData("{Artist} ({Location}, {Show})", "Ann (Live)")]
    [InlineData("{Date}/{Artist}: {Show}", "2024-03-09-Ann- Live")]
    public void OtherPatterns(string pattern, string expected) =>
        Assert.Equal(expected, FileNaming.Format(pattern, D, new(Day, "Ann", "Live")));

    [Fact]
    public void LeavingOutTheDate() => Assert.Equal("Ann - Live - Club", FileNaming.Format(P, D, new(null, "Ann", "Live", "Club")));

    [Fact]
    public void NothingToGoOn() => Assert.Equal("", FileNaming.Format(P, D, new()));

    [Fact]
    public void ReservedAndLongNames()
    {
        Assert.Equal("_CON", FileNaming.Format("{Artist}", D, new(Artist: "CON")));
        Assert.Equal("Con Air", FileNaming.Format("{Artist}", D, new(Artist: "Con Air")));
        Assert.InRange(FileNaming.Format(P, D, new(Day, new string('x', 400))).Length, 100, 200);
    }

    [Fact]
    public void EveryDateFormatRoundTripsInAnyRegion()
    {
        var before = CultureInfo.CurrentCulture;
        try
        {
            foreach (string culture in new[] { "en-US", "en-GB", "th-TH", "de-DE" })
            {
                CultureInfo.CurrentCulture = new CultureInfo(culture);
                foreach (string f in FileNaming.DateFormats)
                    foreach (string pattern in new[] { P, "{Artist} - {Show} - {Location} - {Date}", "{Date}_{Artist}_{Show}_{Location}" })
                    {
                        var parts = new NameParts(Day, "Ann", "Live", "Club");
                        Assert.Equal(parts, FileNaming.Parse(FileNaming.Format(pattern, f, parts) + ".mp3", pattern, f));
                    }
            }
        }
        finally { CultureInfo.CurrentCulture = before; }
    }

    [Fact]
    public void ParsesOtherNames()
    {
        Assert.Equal(new NameParts(Day, "Ann", "", "Club"), FileNaming.Parse("2024-03-09 - Ann - Club.mp3", P, D));
        Assert.Equal(new NameParts(Day, "Ann", "Live", "Club", "02"), FileNaming.Parse("2024-03-09 - Ann - Live - Club (02).mp3", P, D));
        Assert.Equal(Day, FileNaming.Parse("Voice 240309_201500.mp3", P, D)!.Date);
        Assert.Equal(new NameParts(null, "Ann", "Live", "Club"), FileNaming.Parse("Ann - Live - Club.mp3", P, D));
        Assert.Null(FileNaming.Parse("Track01.mp3", P, D));
        Assert.Null(FileNaming.Parse("Voice 249999_1.mp3", P, D));
        Assert.Null(FileNaming.Parse("01 - Some Song - Remix.mp3", P, D));
    }

    [Theory]
    [InlineData("Track01.mp3", "Track01")]
    [InlineData("2024-03-09 - Ann - Live - Club (02).mp3", "02")]
    [InlineData("2024-03-09 - Ann - Live - Club.mp3", "")]
    [InlineData("Voice 240309_201500.mp3", "Voice 240309_201500")]
    public void TrackLabels(string file, string expected) => Assert.Equal(expected, FileNaming.TrackLabel(file, P, D));

    [Fact]
    public void JoiningArtists()
    {
        string J(bool group, params string[] a) => FileNaming.JoinArtists(a, group, 3, "and friends");
        Assert.Equal("", J(true));
        Assert.Equal("A", J(true, "A"));
        Assert.Equal("A and B", J(true, "A", "B"));
        Assert.Equal("A and friends", J(true, "A", "B", "C"));
        Assert.Equal("A, B, and C", J(false, "A", "B", "C"));
    }
}

public class SettingsTests
{
    [Fact]
    public void ImportsTheOldFileAndSaves()
    {
        using var t = new TestFiles();
        File.WriteAllLines(Path.Combine(t.Folder, "settings.ini"),
            ["DefaultDirectory=C:\\a=b", "DefaultBitrate=256k", "FlushTempOnExit=False", "Theme=Dark", "DateFormat=dd.MM.yyyy",
             "GroupAdditionalArtistsThreshold=4", "Artist=Ann", "Artist=Comedian A", "Artist=ann", "Location=Club, Leeds", "junk"]);
        var s = AppSettings.Load(t.Folder);
        Assert.Equal(("C:\\a=b", "256k", false, "Dark", "dd.MM.yyyy", 4), (s.LastFolder, s.AudiobookBitrate, s.DeleteArtworkOnExit, s.Theme, s.DateFormat, s.GroupArtistsFrom));
        Assert.Equal(["Ann"], s.Artists);
        Assert.Equal(["Club, Leeds"], s.Venues);
        s.Artists.Add("Bob");
        s.Save();
        Assert.Equal(["Ann", "Bob"], AppSettings.Load(t.Folder).Artists);
        Assert.True(File.Exists(Path.Combine(t.Folder, "settings.ini"))); // version 2 can still use it
    }

    [Fact]
    public void SurvivesADamagedFile()
    {
        using var t = new TestFiles();
        File.WriteAllText(Path.Combine(t.Folder, "settings.json"), "{ \"Theme\": ");
        var s = AppSettings.Load(t.Folder);
        Assert.Equal("System", s.Theme);
        Assert.NotNull(s.LoadProblem);
        Assert.True(File.Exists(Path.Combine(t.Folder, "settings.json.bad")));
    }
}
