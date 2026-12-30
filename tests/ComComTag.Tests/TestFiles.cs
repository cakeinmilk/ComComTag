using System.Diagnostics;
using ComComTag.Core;

namespace ComComTag.Tests;

/// <summary>A temporary folder of generated MP3s.</summary>
public sealed class TestFiles : IDisposable
{
    public string Folder { get; } = Directory.CreateTempSubdirectory("ComComTagTests-").FullName;
    public static string FFmpeg { get; } = FindFFmpeg();

    private static string FindFFmpeg()
    {
        for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
        {
            string p = Path.Combine(d.FullName, "third_party", "ffmpeg", "ffmpeg.exe");
            if (File.Exists(p)) return p;
        }
        throw new FileNotFoundException("Run build\\setup.ps1 first: the tests need FFmpeg.");
    }

    public static string Run(params string[] args)
    {
        var info = new ProcessStartInfo(FFmpeg) { RedirectStandardError = true, CreateNoWindow = true };
        foreach (string a in args) info.ArgumentList.Add(a);
        using var p = Process.Start(info)!;
        string err = p.StandardError.ReadToEnd();
        p.WaitForExit();
        return err;
    }

    private static readonly Lazy<byte[]> Sample = new(() =>
    {
        string f = Path.Combine(Path.GetTempPath(), $"cct-{Guid.NewGuid():N}.mp3");
        Run("-f", "lavfi", "-i", "sine=440:duration=0.5", "-map_metadata", "-1", "-id3v2_version", "0", f);
        try { return File.ReadAllBytes(f); } finally { File.Delete(f); }
    });

    public string Mp3(string name, TagEdit? tags = null)
    {
        string path = Path.Combine(Folder, name);
        File.WriteAllBytes(path, Sample.Value);
        if (tags is not null) Mp3Tags.Write(path, tags, true);
        return path;
    }

    public string Tone(string name, double seconds, params string[] options)
    {
        string path = Path.Combine(Folder, name);
        Run(["-f", "lavfi", "-i", $"sine=300:duration={seconds}", .. options, path]);
        return path;
    }

    public string[] Names => [.. Directory.GetFiles(Folder).Select(f => Path.GetFileName(f)!).Order(StringComparer.Ordinal)];
    public void Dispose() => Directory.Delete(Folder, true);
}
