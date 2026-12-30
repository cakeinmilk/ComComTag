using System.Collections.ObjectModel;
using System.IO;
using ComComTag.Core;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ComComTag.ViewModels;

public partial class ChapterItem(string path, string title) : ObservableObject
{
    [ObservableProperty, NotifyPropertyChangedFor(nameof(FileName))] private string _path = path;
    [ObservableProperty] private string _title = title;
    [ObservableProperty] private bool _isEditing;
    public string FileName => "From " + System.IO.Path.GetFileName(Path);
    public override string ToString() => Title;
}

public partial class AudiobookViewModel : ObservableObject
{
    private readonly MainViewModel _main;
    private CancellationTokenSource? _cancel;

    public MainViewModel Main => _main;
    public CoverViewModel Cover { get; }
    public ObservableCollection<ChapterItem> Chapters { get; } = [];
    public string[] Bitrates => AppSettings.Bitrates;

    /// <summary>Raised with the chapters that should be selected after they've moved.</summary>
    public event Action<IReadOnlyCollection<ChapterItem>>? SelectChapters;

    [ObservableProperty] private DateTime? _date = DateTime.Today;
    [ObservableProperty] private string _artist, _album = "", _venue = "", _bitrate;
    [ObservableProperty] private string _preview = "";
    [ObservableProperty] private bool _noChapters = true;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanEdit)), NotifyCanExecuteChangedFor(nameof(BuildCommand))] private bool _isBuilding;
    [ObservableProperty] private double _progress;
    [ObservableProperty] private string _progressText = "";

    public bool CanEdit => !IsBuilding;

    public AudiobookViewModel(MainViewModel main)
    {
        _main = main;
        Cover = new CoverViewModel(main);
        _artist = main.Settings.AudiobookArtist;
        _bitrate = main.Settings.AudiobookBitrate;
        Chapters.CollectionChanged += (_, _) => { NoChapters = Chapters.Count == 0; BuildCommand.NotifyCanExecuteChanged(); };
        UpdatePreview();
    }

    partial void OnDateChanged(DateTime? value) => UpdatePreview();
    partial void OnArtistChanged(string value) => UpdatePreview();
    partial void OnAlbumChanged(string value) => UpdatePreview();
    partial void OnVenueChanged(string value) => UpdatePreview();

    private string FileName(string album) => FileNaming.Format(_main.Settings.FilenamePattern, _main.Settings.DateFormat,
        new(Date is { } d ? DateOnly.FromDateTime(d) : null, Artist ?? "", album, Venue ?? "")) + ".m4b";

    public void UpdatePreview() => Preview = FileName(string.IsNullOrWhiteSpace(Album) ? "[Album]" : Album);

    public async Task AddAsync(IReadOnlyList<FileItem> files)
    {
        if (IsBuilding || files.Count == 0) return;
        bool withLength = _main.Settings.ShowDurationInChapters;
        var items = await Task.Run(() => files.Select(f =>
        {
            string title = Path.GetFileNameWithoutExtension(f.Name);
            if (withLength && Mp3Tags.Duration(f.Path) is { Ticks: > 0 } t) title += $" ({(int)t.TotalMinutes:D2}:{t.Seconds:D2})";
            return new ChapterItem(f.Path, title);
        }).ToList());
        foreach (var i in items) Chapters.Add(i);
        if (string.IsNullOrWhiteSpace(Album)) Album = _main.Tagging.Show;
    }

    public void Remove(IReadOnlyCollection<ChapterItem> items)
    {
        if (IsBuilding) return;
        foreach (var i in items) Chapters.Remove(i);
    }

    /// <summary>Moves the selected chapters one place, keeping them together when they reach the end.</summary>
    public void Move(IReadOnlyCollection<ChapterItem> items, int step)
    {
        if (IsBuilding || items.Count == 0) return;
        var order = items.Select(i => Chapters.IndexOf(i)).Order().ToList();
        if (step > 0) order.Reverse();
        if (order[0] + step < 0 || order[0] + step >= Chapters.Count) return;
        foreach (int i in order) Chapters.Move(i, i + step);
        SelectChapters?.Invoke(items);
    }

    /// <summary>Chapters follow their files when those are renamed on the Tag page.</summary>
    public void FilesRenamed(IReadOnlyList<(string OldPath, string NewPath)> renamed)
    {
        var map = renamed.ToDictionary(r => r.OldPath, r => r.NewPath, StringComparer.OrdinalIgnoreCase);
        foreach (var c in Chapters) if (map.TryGetValue(c.Path, out string? path)) c.Path = path;
    }

    private bool CanBuild => Chapters.Count > 0 && !IsBuilding;
    [RelayCommand(CanExecute = nameof(CanBuild))]
    private async Task Build()
    {
        string album = (Album ?? "").Trim(), artist = (Artist ?? "").Trim();
        if (album.Length == 0) { _main.Say("Give the audiobook an album name first.", StatusKind.Warning); return; }
        var dialog = new Microsoft.Win32.SaveFileDialog { Title = "Save the audiobook", Filter = "Audiobook (*.m4b)|*.m4b", DefaultExt = ".m4b", FileName = FileName(album) };
        if (Directory.Exists(_main.Folder)) dialog.InitialDirectory = _main.Folder;
        if (dialog.ShowDialog() != true) return;
        await BuildTo(dialog.FileName, album, artist);
    }

    private async Task BuildTo(string output, string album, string artist)
    {
        _main.Learn([artist], Venue ?? "");
        _main.Say("");
        var request = new AudiobookRequest([.. Chapters.Select(c => new Chapter(c.Path, c.Title))], output, album, artist,
            Date is { } d ? DateOnly.FromDateTime(d) : null, Bitrate, Cover.Chosen);
        using var cancel = _cancel = new CancellationTokenSource();
        Progress = 0;
        ProgressText = "Starting…";
        IsBuilding = true;
        try
        {
            var last = DateTime.MinValue;
            var progress = new Progress<BuildProgress>(p =>
            {
                if (_cancel is null || DateTime.UtcNow - last < TimeSpan.FromMilliseconds(50) && p.Fraction < 0.97) return;
                last = DateTime.UtcNow;
                Progress = p.Fraction;
                ProgressText = p.Message;
            });
            await Task.Run(() => new AudiobookBuilder(AudiobookBuilder.BundledFFmpeg).BuildAsync(request, progress, cancel.Token));
            _main.Say($"Saved “{Path.GetFileName(output)}”.", StatusKind.Success, output);
        }
        catch (OperationCanceledException) { _main.Say("The audiobook was cancelled. Nothing was saved."); }
        catch (Exception e) when (e is AudiobookException or IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception) { _main.Say(e.Message, StatusKind.Error); }
        finally
        {
            _cancel = null;
            IsBuilding = false;
        }
    }

    [RelayCommand]
    public void Cancel()
    {
        ProgressText = "Cancelling…";
        _cancel?.Cancel();
    }
}
