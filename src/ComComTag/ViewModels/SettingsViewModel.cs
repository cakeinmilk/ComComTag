using System.Windows;
using System.Windows.Threading;
using ComComTag.Core;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ComComTag.ViewModels;

public record Choice(string Value, string Label);

/// <summary>The Settings page. Controls bind straight to the settings; the page calls Changed() and it's saved shortly after.</summary>
public partial class SettingsViewModel : ObservableObject
{
    private readonly MainViewModel _main;
    private readonly DispatcherTimer _timer = new() { Interval = TimeSpan.FromMilliseconds(400) };

    public AppSettings S => _main.Settings;
    public MainViewModel Main => _main;
    public Choice[] Themes { get; } = [new("System", "Same as Windows"), new("Light", "Light"), new("Dark", "Dark")];
    public Choice[] DateFormats { get; } = [.. FileNaming.DateFormats.Select(f => new Choice(f, $"{f}   ({FileNaming.FormatDate(DateOnly.FromDateTime(DateTime.Today), f)})"))];
    public int[] GroupSizes { get; } = [2, 3, 4, 5, 6, 7, 8, 9, 10];
    public string[] Bitrates => AppSettings.Bitrates;
    public string Version { get; } = typeof(MainViewModel).Assembly.GetName().Version!.ToString(3);

    [ObservableProperty] private string _artistsText = "", _venuesText = "", _example = "";

    public SettingsViewModel(MainViewModel main)
    {
        _main = main;
        _timer.Tick += (_, _) => Apply();
        ReloadLists();
        UpdateExample();
    }

    public void ReloadLists()
    {
        ArtistsText = string.Join(Environment.NewLine, S.Artists);
        VenuesText = string.Join(Environment.NewLine, S.Venues);
    }

    public void Changed()
    {
        _timer.Stop();
        _timer.Start();
    }

    /// <summary>Applies and saves anything outstanding.</summary>
    public void Flush() { if (_timer.IsEnabled) Apply(); }

    private void Apply()
    {
        _timer.Stop();
        S.Artists = AppSettings.Tidy(ArtistsText.Split('\n'));
        S.Venues = AppSettings.Tidy(VenuesText.Split('\n'));
        ApplyTheme();
        _main.RefreshChoices();
        UpdateExample();
        _main.Tagging.UpdatePreview();
        _main.Audiobook.UpdatePreview();
        _main.SaveSettings();
    }

    public void ApplyTheme()
    {
        var mode = S.Theme switch { "Light" => ThemeMode.Light, "Dark" => ThemeMode.Dark, _ => ThemeMode.System };
        if (Application.Current.ThemeMode != mode) Application.Current.ThemeMode = mode;
    }

    private void UpdateExample()
    {
        string name = FileNaming.Format(S.FilenamePattern, S.DateFormat, new(new(1999, 6, 13), "Wally Bazoom", "Smile Time", "The Aigburth Arms, Liverpool"));
        Example = name.Length > 0 ? name + ".mp3" : "The pattern needs at least one {placeholder}, or files will keep their names.";
    }

    [RelayCommand]
    private void ChooseArtworkFolder()
    {
        var dialog = new Microsoft.Win32.OpenFolderDialog { Title = "Choose where downloaded pictures go" };
        if (dialog.ShowDialog() != true) return;
        S.ArtworkFolder = dialog.FolderName;
        OnPropertyChanged(nameof(S));
        Changed();
    }
}
