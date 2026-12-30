using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using ComComTag.Core;
using ComComTag.Views;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ComComTag.ViewModels;

/// <summary>A cover picture that can come from a file, the clipboard or an Instagram post.</summary>
public partial class CoverViewModel(MainViewModel main) : ObservableObject
{
    /// <summary>Replaced when testing, so the gallery can be tried without Instagram.</summary>
    public static Func<InstagramArtwork> CreateDownloader { get; set; } = () => new InstagramArtwork();

    private CoverImage? _existing;
    private IReadOnlyList<string> _slides = [];

    [ObservableProperty] private BitmapSource? _preview;
    [ObservableProperty] private string _caption = "";
    [ObservableProperty, NotifyCanExecuteChangedFor(nameof(UndoCommand))] private CoverImage? _chosen;
    [ObservableProperty, NotifyCanExecuteChangedFor(nameof(InstagramCommand))] private bool _isDownloading;
    [ObservableProperty] private bool _hasSlides;

    /// <summary>Shows what's already in the file, forgetting any new choice.</summary>
    public void Show(CoverImage? existing, string caption = "")
    {
        _existing = existing;
        _slides = [];
        HasSlides = false;
        Chosen = null;
        Preview = existing is null ? null : CoverLoader.TryDecode(existing.Data, 400);
        Caption = caption;
    }

    private void Choose(CoverImage cover)
    {
        Chosen = cover;
        Preview = CoverLoader.TryDecode(cover.Data, 400);
        Caption = "New cover";
    }

    public void ChooseFile(string path)
    {
        try { Choose(CoverLoader.FromFile(path)); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { main.Say($"“{Path.GetFileName(path)}” couldn't be used as a cover. {e.Message}", StatusKind.Error); }
    }

    [RelayCommand]
    private void Browse()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Choose a cover picture", Filter = $"Pictures|{string.Join(';', CoverLoader.Extensions.Select(e => "*" + e))}" };
        if (dialog.ShowDialog() == true) ChooseFile(dialog.FileName);
    }

    [RelayCommand]
    private void Paste()
    {
        try
        {
            if (Clipboard.ContainsFileDropList() && Clipboard.GetFileDropList() is { Count: > 0 } files) ChooseFile(files[0]!);
            else if (Clipboard.GetImage() is { } image) Choose(CoverLoader.FromBitmap(image));
            else main.Say("There's no picture on the clipboard. Copy one first, then paste it here.");
        }
        catch (Exception e) when (e is System.Runtime.InteropServices.COMException or IOException or NotSupportedException or ArgumentException)
        {
            main.Say("The picture on the clipboard couldn't be read.", StatusKind.Error);
        }
    }

    private bool CanUndo => Chosen is not null;
    [RelayCommand(CanExecute = nameof(CanUndo))]
    private void Undo() => Show(_existing);

    [RelayCommand]
    private void PickSlide()
    {
        var dialog = new PicturePicker(_slides) { Owner = Application.Current.MainWindow };
        if (dialog.ShowDialog() == true && dialog.Selected is { } path) ChooseFile(path);
    }

    private bool CanDownload => !IsDownloading;
    [RelayCommand(CanExecute = nameof(CanDownload))]
    private async Task Instagram()
    {
        string clip = "";
        try { clip = Clipboard.GetText(); } catch (System.Runtime.InteropServices.COMException) { /* another app has it open */ }
        var prompt = new LinkPrompt(clip.Contains("instagram.com/") && InstagramArtwork.PostCode(clip) is not null ? clip.Trim() : "") { Owner = Application.Current.MainWindow };
        if (prompt.ShowDialog() != true) return;

        IsDownloading = true;
        var before = _existing;
        try
        {
            var result = await CreateDownloader().DownloadAsync(prompt.Link, main.Artwork.Folder);
            main.Artwork.Track(result.Files);
            if (!ReferenceEquals(before, _existing)) return; // another file was selected meanwhile
            _slides = result.Files;
            HasSlides = result.Files.Count > 1;
            if (HasSlides) PickSlide();
            else
            {
                ChooseFile(result.Files[0]);
                if (!result.Complete && Chosen is not null)
                    main.Say("Instagram only gave out the post's main picture. If the post has others, try again later to choose from them all, or copy the one you want in your browser and paste it here.");
            }
        }
        catch (ArtworkException e) { main.Say(e.Message, StatusKind.Error); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { main.Say($"The picture couldn't be saved. {e.Message}", StatusKind.Error); }
        finally { IsDownloading = false; }
    }
}
