using System.ComponentModel;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class MainWindow : Window
{
    private MainViewModel Vm => (MainViewModel)DataContext;

    public MainWindow() => InitializeComponent();

    private void OnNavigate(object sender, RoutedEventArgs e)
    {
        if (!IsInitialized) return;
        Vm.Options.Flush();
        foreach (var (nav, view) in new (RadioButton, UserControl)[] { (NavTag, TagView), (NavBook, BookView), (NavSettings, SettingsView), (NavHelp, HelpView) })
            view.Visibility = nav == sender ? Visibility.Visible : Visibility.Collapsed;
        FolderBar.Visibility = sender == NavTag || sender == NavBook ? Visibility.Visible : Visibility.Collapsed;
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);
        bool ctrl = Keyboard.Modifiers == ModifierKeys.Control;
        RadioButton? go = e.Key switch
        {
            Key.F1 => NavHelp,
            Key.D1 when ctrl => NavTag,
            Key.D2 when ctrl => NavBook,
            Key.OemComma when ctrl => NavSettings,
            _ => null,
        };
        if (go is not null) go.IsChecked = true;
        else if (ctrl && e.Key == Key.S && NavTag.IsChecked == true) TagView.Save();
        else if (ctrl && e.Key == Key.B && NavBook.IsChecked == true) BookView.Build();
        else return;
        e.Handled = true;
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] { Length: > 0 } paths) Vm.OpenDropped(paths);
    }

    // Has screen readers read the message out
    private void OnStatusChanged(object? sender, DataTransferEventArgs e) =>
        UIElementAutomationPeer.CreatePeerForElement(StatusText)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);

    protected override void OnClosing(CancelEventArgs e)
    {
        if (Vm.Audiobook.IsBuilding)
        {
            if (!ConfirmDialog.Ask("Stop building?", "The audiobook isn't finished. If you close ComComTag now, it won't be saved.", "Stop and close")) { e.Cancel = true; return; }
            Vm.Audiobook.Cancel();
        }
        Vm.Options.Flush();
        Vm.Artwork.CleanUp();
        base.OnClosing(e);
    }
}
