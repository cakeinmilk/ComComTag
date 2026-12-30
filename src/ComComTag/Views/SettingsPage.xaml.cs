using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class SettingsPage : UserControl
{
    public SettingsPage()
    {
        InitializeComponent();
        // Every kind of control on the page reports a change through one of these
        AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler(OnChanged));
        AddHandler(Selector.SelectionChangedEvent, new SelectionChangedEventHandler(OnChanged));
        AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler(OnChanged));
    }

    private void OnChanged(object sender, RoutedEventArgs e)
    {
        if (IsVisible) (DataContext as SettingsViewModel)?.Changed();
    }

    private void OnInsert(object sender, RoutedEventArgs e)
    {
        PatternBox.SelectedText = (string)((Button)sender).Content;
        PatternBox.Select(PatternBox.SelectionStart + PatternBox.SelectionLength, 0);
        PatternBox.Focus();
    }
}
