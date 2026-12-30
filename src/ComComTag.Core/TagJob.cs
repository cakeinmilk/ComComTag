namespace ComComTag.Core;

/// <summary>Which parts go into the filename. Leaving one out doesn't affect the tags.</summary>
public record NameOptions(bool Date = true, bool Artist = true, bool Show = true, bool Venue = true);

public record FileProblem(string FileName, string Message);
public record TagJobResult(IReadOnlyList<(string OldPath, string NewPath)> Done, IReadOnlyList<FileProblem> Problems);

/// <summary>Tags a set of files and renames them. Never overwrites a file.</summary>
public static class TagJob
{
    /// <summary>The effective values for a file: what was entered, or what the file already has where nothing was.</summary>
    public static NameParts PartsFor(Mp3Info info, TagEdit edit, NameOptions include, AppSettings s) => new(
        include.Date ? edit.Date ?? info.Date : null,
        include.Artist ? FileNaming.JoinArtists(edit.Artists ?? info.Artists, s.GroupArtists, s.GroupArtistsFrom, s.GroupArtistsText) : "",
        include.Show ? edit.Show ?? info.Show : "",
        include.Venue ? edit.Venue ?? info.Venue : "");

    /// <summary>
    /// Picks a new path for each file. Files that would get the same name are numbered, and a name already taken by a
    /// file outside the batch gets " (2)", so nothing is ever replaced.
    /// </summary>
    public static List<string> PlanNames(IReadOnlyList<(string Path, Mp3Info Info)> files, TagEdit edit, NameOptions include, AppSettings s,
        Func<string, bool>? exists = null)
    {
        exists ??= File.Exists;
        string Name(NameParts p) => FileNaming.Format(s.FilenamePattern, s.DateFormat, p);

        var parts = files.Select(f =>
        {
            var p = PartsFor(f.Info, edit, include, s);
            return files.Count > 1 ? p with { Track = FileNaming.TrackLabel(f.Path, s.FilenamePattern, s.DateFormat) } : p;
        }).ToList();

        var names = parts.Select(Name).ToList();
        foreach (var clash in Enumerable.Range(0, files.Count).Where(i => names[i].Length > 0)
                     .GroupBy(i => (Path.GetDirectoryName(files[i].Path), names[i].ToUpperInvariant())).Where(g => g.Count() > 1).ToList())
        {
            int n = 0;
            string digits = clash.Count() > 99 ? "D3" : "D2";
            foreach (int i in clash)
            {
                string number = (++n).ToString(digits);
                names[i] = Name(parts[i] with { Track = parts[i].Track.Length > 0 ? $"{parts[i].Track} {number}" : number });
            }
        }

        var leaving = files.Select(f => f.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var result = new List<string>();
        for (int i = 0; i < files.Count; i++)
        {
            string folder = Path.GetDirectoryName(files[i].Path)!;
            string name = names[i].Length > 0 ? names[i] : Path.GetFileNameWithoutExtension(files[i].Path);
            string path = Path.Combine(folder, name + ".mp3");
            for (int n = 2; taken.Contains(path) || (!leaving.Contains(path) && exists(path)); n++)
                path = Path.Combine(folder, $"{name} ({n}).mp3");
            taken.Add(path);
            result.Add(path);
        }
        return result;
    }

    /// <summary>Tags first, then renames, so a file that can't be tagged keeps its name.</summary>
    public static TagJobResult Run(IReadOnlyList<string> paths, TagEdit edit, NameOptions include, AppSettings s, bool rename, IProgress<int>? progress = null)
    {
        var problems = new List<FileProblem>();
        var tagged = new List<(string Path, Mp3Info Info)>();
        foreach (string path in paths)
        {
            try { tagged.Add((path, Mp3Tags.Write(path, edit, s.FirstArtistIsAlbumArtist))); }
            catch (Exception e) when (Mp3Tags.IsFileProblem(e)) { problems.Add(new(Path.GetFileName(path), Mp3Tags.Explain(e))); }
            progress?.Report(tagged.Count + problems.Count);
        }
        if (!rename) return new(tagged.Select(t => (t.Path, t.Path)).ToList(), problems);

        var done = new List<(string, string)>();
        var targets = PlanNames(tagged, edit, include, s);
        var parked = new List<(string Original, string Temp, string Target)>();
        // Anything whose new name is still held by another file in the batch, or differs only in case, moves out of the way first
        for (int i = 0; i < tagged.Count; i++)
        {
            string from = tagged[i].Path, to = targets[i];
            if (from == to) { done.Add((from, to)); continue; }
            string temp = Path.Combine(Path.GetDirectoryName(from)!, $"~{Guid.NewGuid():N}.mp3");
            try
            {
                if (File.Exists(to))
                {
                    File.Move(from, temp);
                    parked.Add((from, temp, to));
                }
                else
                {
                    File.Move(from, to);
                    done.Add((from, to));
                }
            }
            catch (Exception e) when (Mp3Tags.IsFileProblem(e)) { problems.Add(new(Path.GetFileName(from), "Tagged, but couldn't be renamed. " + Mp3Tags.Explain(e))); }
        }
        foreach (var (original, temp, target) in parked)
        {
            try
            {
                File.Move(temp, target);
                done.Add((original, target));
            }
            catch (Exception e) when (Mp3Tags.IsFileProblem(e))
            {
                string kept = temp;
                try { if (!File.Exists(original)) { File.Move(temp, original); kept = original; } }
                catch (Exception e2) when (Mp3Tags.IsFileProblem(e2)) { /* reported below under its temporary name */ }
                problems.Add(new(Path.GetFileName(original), $"Tagged, but couldn't be renamed. {Mp3Tags.Explain(e)} It is now called {Path.GetFileName(kept)}."));
            }
        }
        return new(done, problems);
    }
}
