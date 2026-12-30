using ComComTag.Core;

namespace ComComTag.Tests;

public class TaggingTests
{
    private static readonly DateOnly Day = new(2024, 3, 9);
    private static readonly AppSettings S = new();
    private static readonly CoverImage Pic = new([0xFF, 0xD8, 0xFF, 0xD9], "image/jpeg");
    private static TagEdit Full => new(Day, ["Ann", "Bob"], "Live", "Club, Leeds", Pic);

    [Fact]
    public void RoundTrip()
    {
        using var t = new TestFiles();
        string f = t.Mp3("a.mp3");
        Assert.False(Mp3Tags.Read(f).HasTags);
        Mp3Tags.Write(f, Full, true);
        var i = Mp3Tags.Read(f);
        Assert.Equal((Day, "Live", "Club, Leeds"), (i.Date, i.Show, i.Venue));
        Assert.Equal(["Ann", "Bob"], i.Artists);
        Assert.Equal(Pic.Data, i.Cover!.Data);
        using var raw = TagLib.File.Create(f);
        Assert.Equal("2024-03-09 - Live - Club, Leeds", raw.Tag.Title);
        Assert.Equal(["Ann"], raw.Tag.AlbumArtists);
        Assert.Equal(2024u, raw.Tag.Year);
    }

    [Theory]
    [InlineData("Up - Down", "Club")]
    [InlineData("Live", "")]
    [InlineData("", "Club")]
    [InlineData("", "")]
    public void AwkwardTitlesRoundTrip(string show, string venue)
    {
        using var t = new TestFiles();
        var i = Mp3Tags.Write(t.Mp3("a.mp3"), new(Day, ["Ann"], show, venue), true);
        Assert.Equal((Day, show, venue), (i.Date, i.Show, i.Venue));
    }

    [Fact]
    public void ReadsVersion2TitlesAndIgnoresOtherPeoples()
    {
        using var t = new TestFiles();
        string f = t.Mp3("a.mp3");
        void Raw(string title, string album, uint year) { using var x = TagLib.File.Create(f); x.Tag.Title = title; x.Tag.Album = album; x.Tag.Year = year; x.Save(); }
        Raw("2024-03-09 - Live - ", "Live", 2024); // version 2 left a dangling dash when there was no venue
        Assert.Equal((Day, ""), (Mp3Tags.Read(f).Date, Mp3Tags.Read(f).Venue));
        Raw("Part 1 - Intro", "Live", 2019);
        Assert.Equal(((DateOnly?)null, ""), (Mp3Tags.Read(f).Date, Mp3Tags.Read(f).Venue)); // a bare year isn't a date
    }

    [Fact]
    public void OnlyChangesWhatWasEdited()
    {
        using var t = new TestFiles();
        string f = t.Mp3("a.mp3", Full);
        var i = Mp3Tags.Write(f, new(Venue: "Hall"), true);
        Assert.Equal((Day, "Live", "Hall", 2), (i.Date, i.Show, i.Venue, i.Artists.Count));
        Assert.NotNull(i.Cover);
    }

    [Fact]
    public void Clearing()
    {
        using var t = new TestFiles();
        string f = t.Mp3("a.mp3", Full);
        using (var x = TagLib.File.Create(f)) { x.Tag.Comment = "keep"; x.Save(); }
        Mp3Tags.Clear(f, everything: false);
        Assert.False(Mp3Tags.Read(f).HasTags);
        Assert.Null(Mp3Tags.Read(f).Date);
        using (var x = TagLib.File.Create(f)) Assert.Equal("keep", x.Tag.Comment);
        Mp3Tags.Clear(f, everything: true);
        using (var x = TagLib.File.Create(f)) Assert.Null(x.Tag.Comment);
    }

    [Fact]
    public void RenamesASingleFile()
    {
        using var t = new TestFiles();
        var r = TagJob.Run([t.Mp3("a.mp3")], Full, new(Date: false), S, rename: true);
        Assert.Empty(r.Problems);
        Assert.Equal(["Ann and Bob - Live - Club, Leeds.mp3"], t.Names);
        Assert.Equal(Day, Mp3Tags.Read(r.Done[0].NewPath).Date); // left out of the name only
    }

    [Fact]
    public void NeverReplacesAnotherFile()
    {
        using var t = new TestFiles();
        string there = t.Mp3("2024-03-09 - Ann - Club.mp3");
        byte[] original = File.ReadAllBytes(there);
        TagJob.Run([t.Mp3("a.mp3")], new(Day, ["Ann"], "", "Club"), new(), S, rename: true);
        Assert.Equal(["2024-03-09 - Ann - Club (2).mp3", "2024-03-09 - Ann - Club.mp3"], t.Names);
        Assert.Equal(original, File.ReadAllBytes(there));
    }

    // In version 2 both of these became "… (Club).mp3", and the second replaced the first
    [Fact]
    public void BatchOfAlreadyNamedFilesStaysDistinct()
    {
        using var t = new TestFiles();
        string[] files = [t.Mp3("2024-03-09 - Ann - Early - Club.mp3"), t.Mp3("2024-03-09 - Ann - Late - Club.mp3")];
        var r = TagJob.Run(files, new(Show: "Live"), new(), S, rename: true);
        Assert.Equal(2, r.Done.Count);
        Assert.Equal(2, t.Names.Length);
    }

    [Fact]
    public void BatchKeepsLabelsAndSeparatesRepeats()
    {
        using var t = new TestFiles();
        var edit = new TagEdit(Day, ["Ann"], "", "Club");
        TagJob.Run([t.Mp3("one (Part).mp3"), t.Mp3("two (Part).mp3"), t.Mp3("Track03.mp3")], edit, new(), S, rename: true);
        Assert.Equal(["2024-03-09 - Ann - Club (Part 01).mp3", "2024-03-09 - Ann - Club (Part 02).mp3", "2024-03-09 - Ann - Club (Track03).mp3"], t.Names);
        // Saving again changes nothing
        TagJob.Run([.. t.Names.Select(n => Path.Combine(t.Folder, n))], edit, new(), S, rename: true);
        Assert.Equal(3, t.Names.Length);
        Assert.Contains("2024-03-09 - Ann - Club (Part 02).mp3", t.Names);
    }

    [Fact]
    public void BatchKeepsEachFilesOwnValues()
    {
        using var t = new TestFiles();
        string a = t.Mp3("2024-03-09 - Ann - Club.mp3", new(Day, ["Ann"], "", "Club"));
        string b = t.Mp3("2024-03-10 - Bob - Club.mp3", new(Day.AddDays(1), ["Bob"], "", "Club"));
        TagJob.Run([a, b], new(Venue: "Hall"), new(), S, rename: true);
        Assert.Equal(["2024-03-09 - Ann - Hall.mp3", "2024-03-10 - Bob - Hall.mp3"], t.Names);
    }

    [Fact]
    public void ChangingOnlyTheCaseAndTakingEachOthersNames()
    {
        using var t = new TestFiles();
        var plain = new AppSettings { FilenamePattern = "{Artist}" };
        TagJob.Run([t.Mp3("ann.mp3")], new(Artists: ["Ann"]), new(), plain, rename: true);
        Assert.Equal(["Ann.mp3"], t.Names);

        // X is tagged Y and Y is tagged X: they swap
        string x = t.Mp3("X.mp3", new(Artists: ["Y"])), y = t.Mp3("Y.mp3", new(Artists: ["X"]));
        var s = new AppSettings { FilenamePattern = "{Artist}{Track}" };
        var paths = TagJob.PlanNames([(x, Mp3Tags.Read(x)), (y, Mp3Tags.Read(y))], new(), new(), s);
        Assert.Equal(2, paths.Distinct().Count());
        var r = TagJob.Run([x, y], new(), new(), s, rename: true);
        Assert.Empty(r.Problems);
        Assert.Equal(3, t.Names.Length);
    }

    [Fact]
    public void AFileThatCannotBeTaggedKeepsItsNameAndIsReported()
    {
        using var t = new TestFiles();
        string good = t.Mp3("good.mp3"), locked = t.Mp3("locked.mp3"), gone = Path.Combine(t.Folder, "gone.mp3");
        TagJobResult r;
        using (File.Open(locked, FileMode.Open, FileAccess.Read, FileShare.Read))
            r = TagJob.Run([good, locked, gone], Full, new(), S, rename: true);
        Assert.Single(r.Done);
        Assert.Equal(["locked.mp3", "gone.mp3"], r.Problems.Select(p => p.FileName));
        Assert.Contains("open in another app", r.Problems[0].Message);
        Assert.Contains("locked.mp3", t.Names);
    }
}
