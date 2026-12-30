using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using ComComTag.Core;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ComComTag.ViewModels;

public enum StatusKind { Info, Success, Warning, Error }

public record FileItem(string Path)
{
    public string Name { get; } = System.IO.Path.GetFileName(Path);
    public override string ToString() => Name; // what screen readers and type-to-find use
}

public partial class MainViewModel : ObservableObject
{
    public AppSettings Settings { get; }
    public ObservableCollection<FileItem> Files { get; } = [];
    public ObservableCollection<string> ArtistChoices { get; } = [];
    public ObservableCollection<string> VenueChoices { get; } = [];
    public TagViewModel Tagging { get; }
    public AudiobookViewModel Audiobook { get; }
    public SettingsViewModel Options { get; }
    public ArtworkStore Artwork { get; }

    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasFolder))] private string _folder = "";
    [ObservableProperty] private int _page;
    [ObservableProperty] private string _fileCount = "";
    [ObservableProperty] private bool _isEmpty = true;
    [ObservableProperty] private string _emptyText = "";
    [ObservableProperty] private string _status = "";
    [ObservableProperty] private StatusKind _statusKind;
    [ObservableProperty] private string _statusFile = "";

    public bool HasFolder => Folder.Length > 0;

    /// <summary>Raised after the file list is rebuilt, with the files that should be selected again.</summary>
    public event Action<IReadOnlyCollection<string>>? FilesReloaded;

    public MainViewModel(AppSettings settings)
    {
        Settings = settings;
        Artwork = new ArtworkStore(settings);
        Tagging = new TagViewModel(this);
        Audiobook = new AudiobookViewModel(this);
        Options = new SettingsViewModel(this);
        RefreshChoices();
        if (Directory.Exists(settings.LastFolder)) OpenFolder(settings.LastFolder);
        else ShowFiles([], []);
        if (settings.LoadProblem is { } problem) Say(problem, StatusKind.Warning);
    }

    public void OpenFolder(string folder, IReadOnlyCollection<string>? select = null)
    {
        string[] files;
        try
        {
            files = [.. Directory.EnumerateFiles(folder).Where(f => Path.GetExtension(f).Equals(".mp3", StringComparison.OrdinalIgnoreCase))
                .Order(StringComparer.Create(CultureInfo.CurrentCulture, CompareOptions.IgnoreCase | CompareOptions.NumericOrdering))];
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            Say($"That folder couldn't be opened. {e.Message}", StatusKind.Error);
            return;
        }
        Folder = folder;
        if (Settings.LastFolder != folder)
        {
            Settings.LastFolder = folder;
            SaveSettings();
        }
        ShowFiles(files, select ?? []);
    }

    private void ShowFiles(string[] files, IReadOnlyCollection<string> select)
    {
        Files.Clear();
        foreach (string f in files) Files.Add(new FileItem(f));
        FileCount = files.Length == 1 ? "1 MP3" : $"{files.Length} MP3s";
        IsEmpty = files.Length == 0;
        EmptyText = HasFolder ? "There are no MP3s in this folder." : "Open a folder of MP3s to begin, or drag one here.";
        FilesReloaded?.Invoke(select);
    }

    /// <summary>Opens a dropped folder, or the folder a dropped MP3 is in with that file selected.</summary>
    public void OpenDropped(string[] paths)
    {
        if (paths.FirstOrDefault(Directory.Exists) is { } folder) { OpenFolder(folder); return; }
        var mp3s = paths.Where(p => Path.GetExtension(p).Equals(".mp3", StringComparison.OrdinalIgnoreCase)).ToList();
        if (mp3s.Count == 0) { Say("Drop a folder or some MP3 files here.", StatusKind.Info); return; }
        string parent = Path.GetDirectoryName(mp3s[0])!;
        OpenFolder(parent, mp3s);
    }

    [RelayCommand]
    private void Browse()
    {
        var dialog = new Microsoft.Win32.OpenFolderDialog { Title = "Open a folder of MP3s" };
        if (Directory.Exists(Folder)) dialog.InitialDirectory = Folder;
        if (dialog.ShowDialog() == true) OpenFolder(dialog.FolderName);
    }

    [RelayCommand]
    private void Refresh()
    {
        if (HasFolder) OpenFolder(Folder, [.. Tagging.Selected.Select(f => f.Path)]);
        else Browse();
    }

    [RelayCommand]
    private void ShowInExplorer()
    {
        if (Directory.Exists(Folder)) Launch(Folder);
        else Say("Open a folder first.", StatusKind.Info);
    }

    [RelayCommand]
    private void ShowStatusFile()
    {
        if (File.Exists(StatusFile)) Launch("explorer.exe", $"/select,\"{StatusFile}\"");
    }

    [RelayCommand] private void DismissStatus() => Say("");
    [RelayCommand] private void OpenLink(string url) => Launch(url);

    private void Launch(string target, string args = "")
    {
        try { Process.Start(new ProcessStartInfo(target, args) { UseShellExecute = true })?.Dispose(); }
        catch (Exception e) when (e is System.ComponentModel.Win32Exception or FileNotFoundException) { Say($"Windows couldn't open that. {e.Message}", StatusKind.Error); }
    }

    public void Say(string message, StatusKind kind = StatusKind.Info, string file = "")
    {
        StatusKind = kind;
        StatusFile = file;
        Status = message;
    }

    public void SaveSettings()
    {
        try { Settings.Save(); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { Say($"Your settings couldn't be saved. {e.Message}", StatusKind.Warning); }
    }

    public void Learn(IEnumerable<string> artists, string venue)
    {
        bool changed = Settings.LearnArtists && AppSettings.Learn(Settings.Artists, artists);
        changed |= Settings.LearnVenues && AppSettings.Learn(Settings.Venues, [venue]);
        if (!changed) return;
        SaveSettings();
        RefreshChoices();
        Options.ReloadLists();
    }

    /// <summary>Adds and removes only what changed: clearing the lists would blank the boxes that use them.</summary>
    public void RefreshChoices()
    {
        Sync(ArtistChoices, Settings.Artists);
        Sync(VenueChoices, Settings.Venues);

        static void Sync(ObservableCollection<string> shown, List<string> wanted)
        {
            for (int i = shown.Count - 1; i >= 0; i--) if (!wanted.Contains(shown[i])) shown.RemoveAt(i);
            for (int i = 0; i < wanted.Count; i++)
            {
                int at = shown.IndexOf(wanted[i]);
                if (at < 0) shown.Insert(i, wanted[i]);
                else if (at != i) shown.Move(at, i);
            }
        }
    }
}

/// <summary>Where downloaded pictures go. Only ever deletes files it downloaded itself.</summary>
public class ArtworkStore(AppSettings settings)
{
    private static readonly string Default = Path.Combine(Path.GetTempPath(), "ComComTag", "Artwork");
    private readonly HashSet<string> _files = [];

    public string Folder => string.IsNullOrWhiteSpace(settings.ArtworkFolder) ? Default : settings.ArtworkFolder;
    public void Track(IEnumerable<string> files) => _files.UnionWith(files);

    public void CleanUp()
    {
        if (!settings.DeleteArtworkOnExit) return;
        foreach (string file in _files)
        {
            try
            {
                File.Delete(file);
                string folder = Path.GetDirectoryName(file)!;
                if (!Directory.EnumerateFileSystemEntries(folder).Any()) Directory.Delete(folder);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException) { /* try the rest */ }
        }
    }
}
