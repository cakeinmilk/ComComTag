using ComComTag.Core;

namespace ComComTag.Tests;

public class AudiobookTests
{
    [Fact]
    public async Task BuildsWithExactChaptersFromMismatchedFiles()
    {
        using var t = new TestFiles();
        string art = Path.Combine(t.Folder, "c.png");
        TestFiles.Run("-f", "lavfi", "-i", "color=red:s=64x64", "-frames:v", "1", art);
        // Different sample rates and channels, an awkward name, and a variable bitrate file with no length header
        string a = t.Tone("it's 1, a.mp3", 2, "-ar", "44100"), b = t.Tone("b.mp3", 3, "-ar", "22050", "-ac", "1"),
               c = t.Tone("c.mp3", 4, "-ar", "48000", "-ac", "2", "-q:a", "9", "-write_xing", "0");
        string output = Path.Combine(t.Folder, "book.m4b");
        var steps = new List<double>();
        await new AudiobookBuilder(TestFiles.FFmpeg).BuildAsync(
            new([new(a, "One; #1 = \\first"), new(b, "Two"), new(c, "Three")], output, "My Book", "Ann", new(2024, 3, 9), "128k", new(File.ReadAllBytes(art), "image/png")),
            new Direct(p => steps.Add(p.Fraction)));

        string info = TestFiles.Run("-i", output);
        Assert.Contains("One; #1 = \\first", info);
        Assert.Contains("attached pic", info);
        using var f = TagLib.File.Create(output, "audio/mp4", TagLib.ReadStyle.Average);
        Assert.Equal(("My Book", "My Book", "Ann"), (f.Tag.Title, f.Tag.Album, f.Tag.FirstAlbumArtist));
        Assert.InRange(f.Properties.Duration.TotalSeconds, 8.9, 9.3);
        var starts = System.Text.RegularExpressions.Regex.Matches(info, @"Chapter #0:\d+: start ([\d.]+)").Select(m => double.Parse(m.Groups[1].Value)).ToArray();
        Assert.Equal(3, starts.Length);
        Assert.InRange(starts[1], 1.95, 2.1);
        Assert.InRange(starts[2], 4.95, 5.2);
        Assert.Equal(steps.Order(), steps);
        Assert.Equal(1, steps[^1]);
        Assert.DoesNotContain(t.Names, n => n.EndsWith(".partial"));
    }

    [Fact]
    public async Task CancellingLeavesTheOldAudiobookAlone()
    {
        using var t = new TestFiles();
        string a = t.Tone("a.mp3", 200), output = Path.Combine(t.Folder, "book.m4b");
        File.WriteAllText(output, "old");
        using var cts = new CancellationTokenSource();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => new AudiobookBuilder(TestFiles.FFmpeg).BuildAsync(
            new([new(a, "A")], output, "B", "", null, "64k", null), new Direct(p => { if (p.Fraction > 0.02) cts.Cancel(); }), cts.Token));
        Assert.Equal("old", File.ReadAllText(output));
        Assert.Equal(["a.mp3", "book.m4b"], t.Names);
    }

    [Fact]
    public async Task BadFilesAreNamed()
    {
        using var t = new TestFiles();
        string bad = Path.Combine(t.Folder, "bad.mp3"), output = Path.Combine(t.Folder, "o.m4b");
        File.WriteAllText(bad, "not audio");
        Task Build(string p) => new AudiobookBuilder(TestFiles.FFmpeg).BuildAsync(new([new(t.Mp3("ok.mp3"), "ok"), new(p, "x")], output, "B", "", null, "64k", null));
        Assert.Contains("bad.mp3", (await Assert.ThrowsAsync<AudiobookException>(() => Build(bad))).Message);
        Assert.Contains("gone.mp3", (await Assert.ThrowsAsync<AudiobookException>(() => Build(Path.Combine(t.Folder, "gone.mp3")))).Message);
        Assert.False(File.Exists(output));
    }

    private class Direct(Action<BuildProgress> action) : IProgress<BuildProgress> { public void Report(BuildProgress p) => action(p); }
}
