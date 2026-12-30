using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class AudiobookPage : UserControl
{
    private AudiobookViewModel Vm => (AudiobookViewModel)DataContext;
    private List<ChapterItem> SelectedChapters => [.. Vm.Chapters.Where(ChapterList.SelectedItems.Contains)];

    public AudiobookPage()
    {
        InitializeComponent();
        DataContextChanged += (_, e) => { if (e.NewValue is AudiobookViewModel vm) vm.SelectChapters += Select; };
    }

    private void Select(IReadOnlyCollection<ChapterItem> items)
    {
        ChapterList.SelectedItems.Clear();
        foreach (var i in items) ChapterList.SelectedItems.Add(i);
        // Moving an item rebuilds its row, so the keyboard focus has to be put back for Ctrl+Up to be repeatable
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () =>
        {
            ChapterList.ScrollIntoView(items.First());
            (ChapterList.ItemContainerGenerator.ContainerFromItem(items.First()) as ListBoxItem)?.Focus();
        });
    }

    public void Build()
    {
        BuildButton.Focus(); // so a date that's still being typed is taken
        if (Vm.BuildCommand.CanExecute(null)) Vm.BuildCommand.Execute(null);
    }

    private async void OnAdd(object sender, RoutedEventArgs e) => await Vm.AddAsync([.. Vm.Main.Files.Where(Available.SelectedItems.Contains)]);
    private async void OnAddAll(object sender, RoutedEventArgs e) => await Vm.AddAsync([.. Vm.Main.Files]);
    private void OnAvailableDoubleClick(object sender, MouseButtonEventArgs e) { if (OnRow(e)) OnAdd(sender, e); }
    private void OnAvailableKey(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;
        OnAdd(sender, e);
        e.Handled = true;
    }

    private void OnUp(object sender, RoutedEventArgs e) => Vm.Move(SelectedChapters, -1);
    private void OnDown(object sender, RoutedEventArgs e) => Vm.Move(SelectedChapters, 1);
    private void OnRemove(object sender, RoutedEventArgs e) => Vm.Remove(SelectedChapters);
    private void OnRename(object sender, RoutedEventArgs e) => StartRename();
    private void OnChapterDoubleClick(object sender, MouseButtonEventArgs e) { if (OnRow(e) && e.OriginalSource is not TextBox) StartRename(); }

    private void StartRename()
    {
        if (ChapterList.SelectedItem is ChapterItem item && Vm.CanEdit) item.IsEditing = true;
    }

    private void OnChapterKey(object sender, KeyEventArgs e)
    {
        if (e.OriginalSource is TextBox) return;
        Key key = e.Key;
        bool ctrl = Keyboard.Modifiers == ModifierKeys.Control;
        if (key == Key.F2) StartRename();
        else if (key is Key.Delete or Key.Back) Vm.Remove(SelectedChapters);
        else if (ctrl && key == Key.Up) Vm.Move(SelectedChapters, -1);
        else if (ctrl && key == Key.Down) Vm.Move(SelectedChapters, 1);
        else return;
        e.Handled = true;
    }

    private void OnEditorShown(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (e.NewValue is not true) return;
        var box = (TextBox)sender;
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () => { box.Focus(); box.SelectAll(); });
    }

    private void OnEditorKey(object sender, KeyEventArgs e)
    {
        if (e.Key is not (Key.Enter or Key.Escape)) return;
        var box = (TextBox)sender;
        Finish(box, e.Key == Key.Enter);
        (ChapterList.ItemContainerGenerator.ContainerFromItem(box.DataContext) as ListBoxItem)?.Focus();
        e.Handled = true;
    }

    private void OnEditorLostFocus(object sender, KeyboardFocusChangedEventArgs e) => Finish((TextBox)sender, true);

    private static void Finish(TextBox box, bool keep)
    {
        if (box.DataContext is not ChapterItem { IsEditing: true } item) return;
        string text = box.Text.Trim();
        item.IsEditing = false;
        if (keep && text.Length > 0) item.Title = text;
        box.GetBindingExpression(TextBox.TextProperty).UpdateTarget();
    }

    private static bool OnRow(MouseButtonEventArgs e)
    {
        for (var d = e.OriginalSource as DependencyObject; d is not null; d = d is Visual ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            if (d is ListBoxItem) return true;
        return false;
    }
}
