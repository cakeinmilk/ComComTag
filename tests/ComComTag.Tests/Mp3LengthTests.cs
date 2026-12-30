using ComComTag.Core;

namespace ComComTag.Tests;

public class Mp3LengthTests
{
    [Theory]
    [InlineData("-b:a", "64k")]
    [InlineData("-b:a", "64k", "-write_xing", "0")]
    [InlineData("-q:a", "9")]
    [InlineData("-q:a", "4", "-write_xing", "0", "-ar", "22050", "-ac", "1")]
    [InlineData("-b:a", "320k", "-ac", "2", "-ar", "48000")]
    [InlineData("-b:a", "16k", "-ar", "11025", "-write_xing", "0")]
    public void WithinAFrameOrTwo(params string[] options)
    {
        using var t = new TestFiles();
        string f = t.Tone("a.mp3", 20, options);
        Mp3Tags.Write(f, new(new(2024, 1, 1), ["Ann"], "Show", "", new(new byte[50_000], "image/jpeg")), true); // tags mustn't be counted
        Assert.InRange(Mp3Tags.Duration(f).TotalSeconds, 19.9, 20.25);
    }

    [Fact]
    public void NotAnMp3()
    {
        using var t = new TestFiles();
        string f = Path.Combine(t.Folder, "x.mp3");
        File.WriteAllText(f, new string('x', 5000));
        Assert.Equal(TimeSpan.Zero, Mp3Tags.Duration(f));
        Assert.Equal(TimeSpan.Zero, Mp3Tags.Duration(f + "gone"));
    }
}
