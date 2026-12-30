using System.IO;
using System.Windows;
using System.Windows.Controls;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class HelpPage : UserControl
{
    public HelpPage()
    {
        InitializeComponent();
        Keys.ItemsSource = new Choice[]
        {
            new("Ctrl+O", "Open a folder"), new("F5", "Refresh the folder"), new("Ctrl+S", "Save tags"), new("Ctrl+B", "Build the audiobook"),
            new("Ctrl+1, Ctrl+2", "Go to Tag or Audiobook"), new("Ctrl+, and F1", "Settings and Help"),
            new("Enter", "Add the selected MP3s as chapters"), new("F2", "Rename a chapter"),
            new("Ctrl+Up, Ctrl+Down", "Move chapters"), new("Delete", "Remove chapters"),
        };
    }

    private void OnLicences(object sender, RoutedEventArgs e)
    {
        string file = Path.Combine(AppContext.BaseDirectory, "THIRD-PARTY-NOTICES.md");
        new TextWindow("Licences", File.Exists(file) ? File.ReadAllText(file) : "The licence file is missing.") { Owner = Window.GetWindow(this) }.ShowDialog();
    }
}
