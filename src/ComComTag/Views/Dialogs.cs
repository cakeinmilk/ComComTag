using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ComComTag.Core;

namespace ComComTag.Views;

/// <summary>A small window with some content above a row of buttons.</summary>
public abstract class DialogBase : Window
{
    private readonly StackPanel _buttons = new() { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new(0, 20, 0, 0) };

    protected DialogBase(string title)
    {
        Title = title;
        ResizeMode = ResizeMode.NoResize;
        SizeToContent = SizeToContent.Height;
        Width = 460;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
    }

    protected void SetBody(UIElement body)
    {
        var panel = new DockPanel { Margin = new(22, 18, 22, 20) };
        DockPanel.SetDock(_buttons, Dock.Bottom);
        panel.Children.Add(_buttons);
        panel.Children.Add(body);
        Content = panel;
    }

    protected Button AddButton(string text, bool main, Action? click = null)
    {
        var b = new Button { Content = text, MinWidth = 100, Height = 34, Margin = new(8, 0, 0, 0), IsDefault = main, IsCancel = !main };
        if (main) b.SetResourceReference(StyleProperty, "AccentButtonStyle");
        b.Click += (_, _) => { if (click is not null) click(); else DialogResult = main; };
        _buttons.Children.Add(b);
        return b;
    }

    protected static TextBlock Text(string text) => new() { Text = text, TextWrapping = TextWrapping.Wrap };
}

public class ConfirmDialog : DialogBase
{
    private ConfirmDialog(string title, string message, string action) : base(title)
    {
        SetBody(Text(message));
        AddButton(action, true);
        AddButton("Cancel", false);
    }

    public static bool Ask(string title, string message, string action) =>
        new ConfirmDialog(title, message, action) { Owner = Application.Current.MainWindow }.ShowDialog() == true;
}

public class LinkPrompt : DialogBase
{
    private readonly TextBox _box = new() { Margin = new(0, 10, 0, 0) };
    public string Link => _box.Text.Trim();

    public LinkPrompt(string initial) : base("Picture from Instagram")
    {
        _box.Text = initial;
        System.Windows.Automation.AutomationProperties.SetName(_box, "Link to the post");
        var panel = new StackPanel();
        panel.Children.Add(Text("Paste the link to a public Instagram post."));
        panel.Children.Add(_box);
        SetBody(panel);
        var get = AddButton("Get picture", true);
        AddButton("Cancel", false);
        void Check() => get.IsEnabled = InstagramArtwork.PostCode(_box.Text) is not null;
        _box.TextChanged += (_, _) => Check();
        Check();
        Loaded += (_, _) => { _box.Focus(); _box.SelectAll(); };
    }
}

public class TextWindow : DialogBase
{
    public TextWindow(string title, string text) : base(title)
    {
        Width = 720;
        SetBody(new TextBox { Text = text, IsReadOnly = true, TextWrapping = TextWrapping.Wrap, Height = 440, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        AddButton("Close", false);
    }
}

/// <summary>Picks one picture from a post that has several.</summary>
public class PicturePicker : DialogBase
{
    private readonly IReadOnlyList<string> _files;
    private readonly Image _image = new() { Stretch = Stretch.Uniform, Height = 440 };
    private readonly TextBlock _count = new() { HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
    private int _index;

    public string? Selected => _files.Count > 0 ? _files[_index] : null;

    public PicturePicker(IReadOnlyList<string> files) : base("Choose a picture")
    {
        _files = files;
        Width = 600;
        var nav = new DockPanel { Margin = new(0, 12, 0, 0) };
        nav.Children.Add(Arrow("\uE76B", "Previous picture", -1, Dock.Left));
        nav.Children.Add(Arrow("\uE76C", "Next picture", 1, Dock.Right));
        nav.Children.Add(_count);
        var panel = new StackPanel();
        panel.Children.Add(_image);
        panel.Children.Add(nav);
        SetBody(panel);
        AddButton("Use this picture", true);
        AddButton("Cancel", false);
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key is not (Key.Left or Key.Right)) return;
            Go(e.Key == Key.Left ? -1 : 1);
            e.Handled = true;
        };
        Go(0);
    }

    private Button Arrow(string glyph, string name, int step, Dock dock)
    {
        var b = new Button { Content = glyph, ToolTip = name, Style = (Style)Application.Current.Resources["IconButton"] };
        b.Click += (_, _) => Go(step);
        DockPanel.SetDock(b, dock);
        return b;
    }

    private void Go(int step)
    {
        if (_files.Count == 0) return;
        _index = (_index + step + _files.Count) % _files.Count;
        try { _image.Source = CoverLoader.Decode(System.IO.File.ReadAllBytes(_files[_index]), 1000); }
        catch (System.IO.IOException) { _image.Source = null; }
        _count.Text = $"{_index + 1} of {_files.Count}";
    }
}
