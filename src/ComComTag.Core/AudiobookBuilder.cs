using System.Diagnostics;
using System.Text;

namespace ComComTag.Core;

public record Chapter(string Path, string Title);

public record AudiobookRequest(IReadOnlyList<Chapter> Chapters, string OutputPath, string Album, string Artist, DateOnly? Date, string Bitrate, CoverImage? Cover);

public record BuildProgress(double Fraction, string Message);

public class AudiobookException(string message) : Exception(message);

/// <summary>
/// Joins MP3s into one M4B with chapters. Each file is decoded to plain audio and fed to a single encoder, so files with
/// different sample rates mix safely, and chapter marks come from the audio actually written, not from the length in the
/// MP3 header (which is often wrong for variable bitrate files).
/// </summary>
public class AudiobookBuilder(string ffmpegPath)
{
    private const int SampleRate = 44100, BytesPerSecond = SampleRate * 2 * 2; // 16-bit stereo

    /// <summary>The copy that comes with the app.</summary>
    public static string BundledFFmpeg => Path.Combine(AppContext.BaseDirectory, "ffmpeg", "ffmpeg.exe");

    public async Task BuildAsync(AudiobookRequest request, IProgress<BuildProgress>? progress = null, CancellationToken cancel = default)
    {
        if (!File.Exists(ffmpegPath)) throw new AudiobookException("FFmpeg, which is needed to build audiobooks, is missing. Reinstalling ComComTag should fix this.");
        if (request.Chapters.Count == 0) throw new AudiobookException("There are no chapters to build.");
        if (request.Chapters.FirstOrDefault(c => !File.Exists(c.Path)) is { } missing)
            throw new AudiobookException($"This file has been moved or deleted:\n{missing.Path}");

        string output = Path.GetFullPath(request.OutputPath);
        string partial = output + ".partial"; // only replaces an existing audiobook once it's complete
        string work = Directory.CreateTempSubdirectory("ComComTag-").FullName;
        try
        {
            string audio = Path.Combine(work, "audio.m4a");
            var ends = await EncodeAsync(request, audio, progress, cancel);

            progress?.Report(new(0.98, "Adding chapters and cover art…"));
            string metadata = Path.Combine(work, "metadata.txt");
            await File.WriteAllTextAsync(metadata, Metadata(request, ends), new UTF8Encoding(false), cancel);
            List<string> args = ["-i", audio, "-i", metadata];
            if (request.Cover is { } cover)
            {
                string image = Path.Combine(work, cover.MimeType == "image/png" ? "cover.png" : "cover.jpg");
                await File.WriteAllBytesAsync(image, cover.Data, cancel);
                args.AddRange(["-i", image, "-map", "0:a", "-map", "2:v", "-c:v", "copy", "-disposition:v:0", "attached_pic"]);
            }
            else args.AddRange(["-map", "0:a"]);
            args.AddRange(["-c:a", "copy", "-map_metadata", "1", "-map_chapters", "1", "-movflags", "+faststart", "-f", "ipod", "-y", partial]);

            using (var mux = Start(args))
            {
                var errors = mux.StandardError.ReadToEndAsync(CancellationToken.None);
                await FinishAsync(mux, cancel);
                if (mux.ExitCode != 0) throw new AudiobookException("The audiobook couldn't be written.\n" + LastLines(await errors));
            }
            cancel.ThrowIfCancellationRequested();
            File.Move(partial, output, overwrite: true);
            progress?.Report(new(1, "Done"));
        }
        finally
        {
            TryDelete(() => File.Delete(partial));
            TryDelete(() => Directory.Delete(work, recursive: true));
        }
    }

    /// <summary>Returns the end of each chapter in milliseconds.</summary>
    private async Task<List<long>> EncodeAsync(AudiobookRequest request, string audio, IProgress<BuildProgress>? progress, CancellationToken cancel)
    {
        double expected = Math.Max(1, request.Chapters.Sum(c => Mp3Tags.Duration(c.Path).TotalSeconds)) * BytesPerSecond;
        long total = 0;
        var ends = new List<long>();
        using var encoder = Start(["-f", "s16le", "-ar", $"{SampleRate}", "-ac", "2", "-i", "pipe:0", "-c:a", "aac", "-b:a", request.Bitrate, "-y", audio], input: true);
        var encoderErrors = encoder.StandardError.ReadToEndAsync(CancellationToken.None);
        try
        {
            byte[] buffer = new byte[1 << 17];
            for (int i = 0; i < request.Chapters.Count; i++)
            {
                Chapter chapter = request.Chapters[i];
                string name = Path.GetFileName(chapter.Path), message = $"Chapter {i + 1} of {request.Chapters.Count}: {chapter.Title}";
                progress?.Report(new(Math.Min(0.97, total / expected), message));
                using var decoder = Start(["-i", chapter.Path, "-map", "0:a:0", "-f", "s16le", "-ar", $"{SampleRate}", "-ac", "2", "pipe:1"]);
                var errors = decoder.StandardError.ReadToEndAsync(CancellationToken.None);
                long start = total;
                try
                {
                    var source = decoder.StandardOutput.BaseStream;
                    for (int n; (n = await source.ReadAsync(buffer, cancel)) > 0;)
                    {
                        try { await encoder.StandardInput.BaseStream.WriteAsync(buffer.AsMemory(0, n), cancel); }
                        catch (IOException) { throw new AudiobookException("The encoder stopped unexpectedly.\n" + LastLines(await encoderErrors)); }
                        total += n;
                        progress?.Report(new(Math.Min(0.97, total / expected), message));
                    }
                    await FinishAsync(decoder, cancel);
                }
                finally { Kill(decoder); }
                if (decoder.ExitCode != 0 || total == start) throw new AudiobookException($"“{name}” couldn't be read as audio.\n" + LastLines(await errors));
                ends.Add(total * 1000 / BytesPerSecond);
            }
            encoder.StandardInput.Close();
            await FinishAsync(encoder, cancel);
            if (encoder.ExitCode != 0) throw new AudiobookException("The audio couldn't be encoded.\n" + LastLines(await encoderErrors));
            return ends;
        }
        finally { Kill(encoder); }
    }

    internal static string Metadata(AudiobookRequest r, IReadOnlyList<long> ends)
    {
        var sb = new StringBuilder(";FFMETADATA1\n");
        void Line(string key, string value) { if (value.Length > 0) sb.Append(key).Append('=').Append(Escape(value)).Append('\n'); }
        Line("title", r.Album);
        Line("album", r.Album);
        Line("artist", r.Artist);
        Line("album_artist", r.Artist);
        Line("date", r.Date?.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) ?? "");
        Line("genre", "Audiobook");
        Line("media_type", "2"); // tells Apple players this is an audiobook
        long start = 0;
        for (int i = 0; i < r.Chapters.Count; i++)
        {
            sb.Append($"\n[CHAPTER]\nTIMEBASE=1/1000\nSTART={start}\nEND={ends[i]}\n");
            Line("title", r.Chapters[i].Title);
            start = ends[i];
        }
        return sb.ToString();
    }

    internal static string Escape(string s) => s.Replace("\\", "\\\\").Replace("=", "\\=").Replace(";", "\\;").Replace("#", "\\#").Replace("\r", "").Replace("\n", " ");

    private Process Start(IEnumerable<string> args, bool input = false)
    {
        var info = new ProcessStartInfo(ffmpegPath)
        {
            UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
            StandardErrorEncoding = Encoding.UTF8,
        };
        foreach (string a in (string[])["-hide_banner", "-loglevel", "error", .. args]) info.ArgumentList.Add(a);
        var p = Process.Start(info) ?? throw new AudiobookException("FFmpeg couldn't be started.");
        if (!input) p.StandardInput.Close();
        return p;
    }

    private static async Task FinishAsync(Process p, CancellationToken cancel)
    {
        try { await p.WaitForExitAsync(cancel); }
        finally { Kill(p); }
    }

    private static void Kill(Process p)
    {
        try
        {
            if (p.HasExited) return;
            p.Kill(entireProcessTree: true);
            p.WaitForExit(5000); // so its files can be deleted
        }
        catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { /* it exited by itself */ }
    }

    private static void TryDelete(Action delete)
    {
        try { delete(); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { /* left for Windows to clean up */ }
    }

    private static string LastLines(string text) =>
        string.Join('\n', text.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).TakeLast(4));
}
