using System.Text.Json;
using System.Text.Json.Serialization;

namespace ComComTag.Core;

public class AppSettings
{
    public string LastFolder { get; set; } = "";
    public string Theme { get; set; } = "System";
    public List<string> Artists { get; set; } = ["Various Artists"];
    public List<string> Venues { get; set; } = [];
    public bool LearnArtists { get; set; } = true;
    public bool LearnVenues { get; set; } = true;

    public string DateFormat { get; set; } = FileNaming.DefaultDateFormat;
    public string FilenamePattern { get; set; } = FileNaming.DefaultPattern;
    public bool GroupArtists { get; set; } = true;
    public int GroupArtistsFrom { get; set; } = 3;
    public string GroupArtistsText { get; set; } = "and friends";

    public bool FirstArtistIsAlbumArtist { get; set; } = true;
    public bool ClearRemovesEverything { get; set; } = true;

    public string AudiobookBitrate { get; set; } = "128k";
    public string AudiobookArtist { get; set; } = "Various Artists";
    public bool ShowDurationInChapters { get; set; } = true;

    public string ArtworkFolder { get; set; } = "";
    public bool DeleteArtworkOnExit { get; set; } = true;

    public static readonly string[] Bitrates = ["64k", "96k", "128k", "192k", "256k", "320k"];

    [JsonIgnore] public string DataFolder { get; private set; } = DefaultDataFolder;
    /// <summary>Set when the settings file couldn't be read, so the app can say so.</summary>
    [JsonIgnore] public string? LoadProblem { get; private set; }

    /// <summary>%APPDATA%\ComComTag, unless COMCOMTAG_DATA says otherwise (used for testing).</summary>
    public static string DefaultDataFolder =>
        Environment.GetEnvironmentVariable("COMCOMTAG_DATA") is { Length: > 0 } folder
            ? folder
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ComComTag");

    private static readonly JsonSerializerOptions Json = new() { WriteIndented = true };

    public static AppSettings Load(string? dataFolder = null)
    {
        dataFolder ??= DefaultDataFolder;
        string file = Path.Combine(dataFolder, "settings.json");
        string oldFile = Path.Combine(dataFolder, "settings.ini"); // versions 1 and 2
        AppSettings? s = null;
        string? problem = null;
        try
        {
            if (File.Exists(file)) s = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(file), Json);
            else if (File.Exists(oldFile)) s = FromIni(File.ReadAllLines(oldFile));
        }
        catch (Exception e) when (e is JsonException or IOException or UnauthorizedAccessException)
        {
            problem = "Your settings couldn't be read, so the defaults are being used.";
            try { if (File.Exists(file)) File.Copy(file, file + ".bad", overwrite: true); } catch (Exception) { /* only a courtesy copy */ }
        }
        s ??= new AppSettings();
        s.DataFolder = dataFolder;
        s.LoadProblem = problem;
        s.Repair();
        return s;
    }

    /// <summary>Written to a temporary file first, so a crash part-way can't leave half a settings file.</summary>
    public void Save()
    {
        Directory.CreateDirectory(DataFolder);
        string file = Path.Combine(DataFolder, "settings.json");
        File.WriteAllText(file + ".tmp", JsonSerializer.Serialize(this, Json));
        File.Move(file + ".tmp", file, overwrite: true);
    }

    private void Repair()
    {
        Artists = Tidy(Artists);
        Venues = Tidy(Venues);
        LastFolder ??= "";
        ArtworkFolder ??= "";
        AudiobookArtist ??= "";
        if (Theme is not ("Light" or "Dark")) Theme = "System";
        if (!FileNaming.DateFormats.Contains(DateFormat)) DateFormat = FileNaming.DefaultDateFormat;
        if (string.IsNullOrWhiteSpace(FilenamePattern)) FilenamePattern = FileNaming.DefaultPattern;
        if (!Bitrates.Contains(AudiobookBitrate)) AudiobookBitrate = "128k";
        if (GroupArtistsFrom < 2) GroupArtistsFrom = 3;
        if (string.IsNullOrWhiteSpace(GroupArtistsText)) GroupArtistsText = "and friends";
    }

    /// <summary>Trims entries and drops blanks and repeats, keeping the order.</summary>
    public static List<string> Tidy(IEnumerable<string>? names) =>
        [.. (names ?? []).Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n.Trim()).Distinct(StringComparer.CurrentCultureIgnoreCase)];

    /// <summary>Adds names that aren't in the list yet. Returns whether anything was added.</summary>
    public static bool Learn(List<string> list, IEnumerable<string> names)
    {
        int before = list.Count;
        foreach (string n in names)
            if (!string.IsNullOrWhiteSpace(n) && !list.Contains(n.Trim(), StringComparer.CurrentCultureIgnoreCase)) list.Add(n.Trim());
        return list.Count != before;
    }

    internal static AppSettings FromIni(IEnumerable<string> lines)
    {
        var s = new AppSettings();
        List<string> artists = [], venues = [];
        foreach (string raw in lines)
        {
            int eq = raw.IndexOf('=');
            if (eq < 1) continue;
            string value = raw[(eq + 1)..].Trim();
            bool? flag = bool.TryParse(value, out bool b) ? b : null;
            switch (raw[..eq].Trim())
            {
                case "DefaultDirectory": s.LastFolder = value; break;
                case "Artist": artists.Add(value); break;
                case "Location": venues.Add(value); break;
                case "DefaultBitrate": s.AudiobookBitrate = value; break;
                case "InstaTempDir": s.ArtworkFolder = value; break;
                case "FlushTempOnExit": s.DeleteArtworkOnExit = flag ?? s.DeleteArtworkOnExit; break;
                case "AutoAddArtists": s.LearnArtists = flag ?? s.LearnArtists; break;
                case "AutoAddLocations": s.LearnVenues = flag ?? s.LearnVenues; break;
                case "UseFirstArtistAsAlbumArtist": s.FirstArtistIsAlbumArtist = flag ?? s.FirstArtistIsAlbumArtist; break;
                case "GroupAdditionalArtists": s.GroupArtists = flag ?? s.GroupArtists; break;
                case "GroupAdditionalArtistsThreshold": if (int.TryParse(value, out int n)) s.GroupArtistsFrom = n; break;
                case "GroupAdditionalArtistsText": s.GroupArtistsText = value; break;
                case "DefaultM4bArtist": s.AudiobookArtist = value; break;
                case "AppendChapterDuration": s.ShowDurationInChapters = flag ?? s.ShowDurationInChapters; break;
                case "ClearErasesAllTags": s.ClearRemovesEverything = flag ?? s.ClearRemovesEverything; break;
                case "Theme": s.Theme = value; break;
                case "DateFormat": s.DateFormat = value; break;
                case "FilenamePattern": s.FilenamePattern = value; break;
            }
        }
        // The old app filled the lists with made-up examples on first run
        string[] examples = ["Comedian A", "Comedian B", "Venue 1, City", "Venue 2, City", "Studio A", "Main Stage", "Default Location"];
        if (artists.Count > 0) s.Artists = [.. artists.Except(examples)];
        s.Venues = [.. venues.Except(examples)];
        return s;
    }
}
