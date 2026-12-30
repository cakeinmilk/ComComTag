using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using ComComTag.Core;
using ComComTag.Views;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ComComTag.ViewModels;

public partial class ArtistEntry(string text, Action changed) : ObservableObject
{
    [ObservableProperty] private string _text = text;
    [ObservableProperty] private bool _isExtra;
    partial void OnTextChanged(string value) => changed();
}

/// <summary>
/// The Tag page. With several files selected, a field whose value differs between them starts out empty and "mixed":
/// unless something is entered there, each file keeps its own value.
/// </summary>
public partial class TagViewModel : ObservableObject
{
    private readonly MainViewModel _main;
    private List<(string Path, Mp3Info Info)> _loaded = [];
    private bool _filling;
    private int _loadId;
    private (DateTime? Date, List<string> Artists, string Show, string Venue)? _copied;

    public MainViewModel Main => _main;
    public CoverViewModel Cover { get; }
    public ObservableCollection<ArtistEntry> Artists { get; } = [];
    public IReadOnlyList<FileItem> Selected { get; private set; } = [];

    [ObservableProperty] private DateTime? _date;
    [ObservableProperty] private string _show = "";
    [ObservableProperty] private string _venue = "";
    [ObservableProperty] private bool _dateMixed, _artistsMixed, _showMixed, _venueMixed;
    [ObservableProperty] private bool _nameDate = true, _nameArtist = true, _nameShow = true, _nameVenue = true;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(SaveText))] private bool _rename = true;
    [ObservableProperty] private string _heading = "Nothing selected";
    [ObservableProperty] private string _preview = "";
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanEdit))]
    [NotifyCanExecuteChangedFor(nameof(SaveCommand), nameof(ClearCommand), nameof(FromNameCommand), nameof(CopyCommand), nameof(PasteCommand))]
    private bool _isBusy;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanEdit))]
    [NotifyCanExecuteChangedFor(nameof(SaveCommand), nameof(ClearCommand), nameof(FromNameCommand), nameof(CopyCommand), nameof(PasteCommand))]
    private bool _hasSelection;

    public bool CanEdit => HasSelection && !IsBusy;
    public string SaveText => Rename ? "Save tags and rename" : "Save tags";

    public TagViewModel(MainViewModel main)
    {
        _main = main;
        Cover = new CoverViewModel(main);
        SetArtists([]);
    }

    partial void OnDateChanged(DateTime? value) { if (!_filling) DateMixed = false; UpdatePreview(); }
    partial void OnShowChanged(string value) { if (!_filling) ShowMixed = false; UpdatePreview(); }
    partial void OnVenueChanged(string value) { if (!_filling) VenueMixed = false; UpdatePreview(); }
    partial void OnNameDateChanged(bool value) => UpdatePreview();
    partial void OnNameArtistChanged(bool value) => UpdatePreview();
    partial void OnNameShowChanged(bool value) => UpdatePreview();
    partial void OnNameVenueChanged(bool value) => UpdatePreview();
    partial void OnRenameChanged(bool value) => UpdatePreview();

    private void ArtistChanged()
    {
        if (!_filling) ArtistsMixed = false;
        AddArtistCommand.NotifyCanExecuteChanged();
        UpdatePreview();
    }

    private void SetArtists(IEnumerable<string> names)
    {
        Artists.Clear();
        foreach (string n in names.DefaultIfEmpty("")) Artists.Add(new ArtistEntry(n, ArtistChanged) { IsExtra = Artists.Count > 0 });
        AddArtistCommand.NotifyCanExecuteChanged();
    }

    private bool CanAddArtist => Artists.All(a => !string.IsNullOrWhiteSpace(a.Text));
    [RelayCommand(CanExecute = nameof(CanAddArtist))]
    private void AddArtist()
    {
        Artists.Add(new ArtistEntry("", ArtistChanged) { IsExtra = true });
        AddArtistCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand]
    private void RemoveArtist(ArtistEntry entry)
    {
        Artists.Remove(entry);
        ArtistChanged();
    }

    private List<string> EnteredArtists => AppSettings.Tidy(Artists.Select(a => a.Text));

    /// <summary>Reads the tags of newly selected files in the background and fills in the form.</summary>
    public async Task SelectAsync(IReadOnlyList<FileItem> files)
    {
        int id = ++_loadId;
        Selected = files;
        var loaded = files.Count == 0 ? [] : await Task.Run(() =>
        {
            var list = new List<(string, Mp3Info)>();
            foreach (var f in files)
            {
                if (id != _loadId) return list; // the selection has moved on
                try { list.Add((f.Path, Mp3Tags.Read(f.Path))); }
                catch (Exception e) when (Mp3Tags.IsFileProblem(e)) { list.Add((f.Path, new Mp3Info(null, [], "", "", null, false))); }
            }
            return list;
        });
        if (id != _loadId) return;
        _loaded = loaded;
        HasSelection = files.Count > 0;
        Fill();
    }

    private void Fill()
    {
        var infos = _loaded.Select(l => l.Info).ToList();
        _filling = true;
        try
        {
            bool Same<T>(Func<Mp3Info, T> get) => infos.Select(get).Distinct().Count() <= 1;
            var first = infos.FirstOrDefault() ?? new Mp3Info(null, [], "", "", null, false);
            DateMixed = !Same(i => i.Date);
            ArtistsMixed = !Same(i => string.Join('\0', i.Artists));
            ShowMixed = !Same(i => i.Show);
            VenueMixed = !Same(i => i.Venue);
            Date = DateMixed ? null : first.Date?.ToDateTime(TimeOnly.MinValue);
            SetArtists(ArtistsMixed ? [] : first.Artists);
            Show = ShowMixed ? "" : first.Show;
            Venue = VenueMixed ? "" : first.Venue;
            int covers = infos.Count(i => i.Cover is not null);
            Cover.Show(infos.Count == 1 ? first.Cover : null,
                infos.Count <= 1 ? "" : covers == 0 ? "None of these files has a cover" : $"{covers} of {infos.Count} have a cover, which is kept unless you choose a new one");
        }
        finally { _filling = false; }
        Heading = infos.Count switch
        {
            0 => "Nothing selected",
            1 => infos[0].HasTags ? "1 file selected" : "1 file selected, no tags yet",
            _ => $"{infos.Count} files selected",
        };
        UpdatePreview();
    }

    private TagEdit CurrentEdit() => new(
        Date is { } d ? DateOnly.FromDateTime(d) : null,
        ArtistsMixed ? null : EnteredArtists,
        ShowMixed ? null : (Show ?? "").Trim(),
        VenueMixed ? null : (Venue ?? "").Trim(),
        Cover.Chosen);

    private NameOptions CurrentOptions => new(NameDate, NameArtist, NameShow, NameVenue);

    public void UpdatePreview()
    {
        if (_filling) return;
        if (_loaded.Count == 0) { Preview = ""; return; }
        if (!Rename) { Preview = "Filenames stay as they are."; return; }
        var existing = _main.Files.Select(f => f.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var names = TagJob.PlanNames(_loaded, CurrentEdit(), CurrentOptions, _main.Settings, existing.Contains).Select(p => Path.GetFileName(p)!).ToList();
        Preview = string.Join('\n', names.Take(3)) + (names.Count > 3 ? $"\n…and {names.Count - 3} more" : "");
    }

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private async Task Save()
    {
        var edit = CurrentEdit();
        if (_loaded.Count == 1 && edit is { Artists.Count: 0, Show: "", Venue: "" })
        {
            _main.Say("Enter an artist, a show or a venue first.", StatusKind.Warning);
            return;
        }
        var paths = _loaded.Select(l => l.Path).ToList();
        var options = CurrentOptions;
        bool rename = Rename;
        TagJobResult result;
        IsBusy = true;
        try
        {
            int total = paths.Count;
            var progress = new Progress<int>(n => { if (IsBusy) Heading = $"Saving {n} of {total}…"; });
            result = await Task.Run(() => TagJob.Run(paths, edit, options, _main.Settings, rename, progress));
        }
        finally { IsBusy = false; }

        _main.Learn(edit.Artists ?? [], edit.Venue ?? "");
        _main.Audiobook.FilesRenamed(result.Done);
        // If nothing worked, leave the form as it is so nothing has to be typed again
        if (result.Done.Count > 0) _main.OpenFolder(_main.Folder, [.. result.Done.Select(d => d.NewPath), .. paths]);
        else Heading = paths.Count == 1 ? "1 file selected" : $"{paths.Count} files selected";
        Report(result.Done.Count, result.Problems, rename ? "Tagged and renamed" : "Tagged");
    }

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private async Task Clear()
    {
        bool everything = _main.Settings.ClearRemovesEverything;
        var paths = _loaded.Select(l => l.Path).ToList();
        string files = paths.Count == 1 ? $"“{Path.GetFileName(paths[0])}”" : $"these {paths.Count} files";
        if (!ConfirmDialog.Ask("Clear tags?", (everything
                ? $"This removes every tag from {files}, including the cover and anything added by other apps."
                : $"This removes the artist, show, venue, date and cover from {files}. Other tags are kept.") + " It can't be undone.", "Clear tags")) return;
        var problems = new List<FileProblem>();
        IsBusy = true;
        try
        {
            await Task.Run(() =>
            {
                foreach (string p in paths)
                {
                    try { Mp3Tags.Clear(p, everything); }
                    catch (Exception e) when (Mp3Tags.IsFileProblem(e)) { problems.Add(new(Path.GetFileName(p), Mp3Tags.Explain(e))); }
                }
            });
        }
        finally { IsBusy = false; }
        await SelectAsync(Selected);
        Report(paths.Count - problems.Count, problems, "Cleared the tags of");
    }

    private void Report(int done, IReadOnlyList<FileProblem> problems, string verb)
    {
        string good = $"{verb} {(done == 1 ? "1 file" : $"{done} files")}.";
        if (problems.Count == 0) { _main.Say(good, StatusKind.Success); return; }
        string bad = string.Join('\n', problems.Take(3).Select(p => $"{p.FileName}: {p.Message}")) + (problems.Count > 3 ? $"\n…and {problems.Count - 3} more" : "");
        _main.Say((done > 0 ? good + " " : "") + $"{(problems.Count == 1 ? "1 file" : $"{problems.Count} files")} had a problem:\n{bad}", StatusKind.Error);
    }

    private bool HasOne => CanEdit && Selected.Count == 1;

    [RelayCommand(CanExecute = nameof(HasOne))]
    private void FromName()
    {
        if (FileNaming.Parse(Selected[0].Name, _main.Settings.FilenamePattern, _main.Settings.DateFormat) is not { } p)
        {
            _main.Say("This filename doesn't follow your naming pattern, so nothing could be read from it.");
            return;
        }
        if (p.Date is { } d) Date = d.ToDateTime(TimeOnly.MinValue);
        if (p.Artist.Length > 0) SetArtists([p.Artist]);
        if (p.Show.Length > 0) Show = p.Show;
        if (p.Venue.Length > 0) Venue = p.Venue;
        UpdatePreview();
    }

    [RelayCommand(CanExecute = nameof(HasOne))]
    private void Copy()
    {
        _copied = (Date, EnteredArtists, Show, Venue);
        PasteCommand.NotifyCanExecuteChanged();
        _main.Say("Details copied. Select other files and paste them there.");
    }

    private bool CanPaste => CanEdit && _copied is not null;
    [RelayCommand(CanExecute = nameof(CanPaste))]
    private void Paste()
    {
        if (_copied is not { } c) return;
        Date = c.Date;
        SetArtists(c.Artists);
        ArtistsMixed = ShowMixed = VenueMixed = false;
        Show = c.Show;
        Venue = c.Venue;
        UpdatePreview();
    }
}
