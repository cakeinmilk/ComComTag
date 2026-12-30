using System.Windows;
using System.Windows.Controls;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class TagPage : UserControl
{
    private bool _reselecting;
    private TagViewModel Vm => (TagViewModel)DataContext;

    public TagPage()
    {
        InitializeComponent();
        DataContextChanged += (_, e) => { if (e.NewValue is TagViewModel vm) vm.Main.FilesReloaded += Reselect; };
    }

    private async void OnSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_reselecting) return;
        await Vm.SelectAsync([.. Vm.Main.Files.Where(FileList.SelectedItems.Contains)]); // in list order, not the order they were clicked
    }

    private async void Reselect(IReadOnlyCollection<string> paths)
    {
        _reselecting = true;
        var wanted = paths.ToHashSet(StringComparer.OrdinalIgnoreCase);
        var items = Vm.Main.Files.Where(f => wanted.Contains(f.Path)).ToList();
        FileList.SelectedItems.Clear();
        foreach (var i in items) FileList.SelectedItems.Add(i);
        if (items.Count > 0) FileList.ScrollIntoView(items[0]);
        _reselecting = false;
        await Vm.SelectAsync(items);
    }

    public void Save()
    {
        SaveButton.Focus(); // so a date that's still being typed is taken
        if (Vm.SaveCommand.CanExecute(null)) Vm.SaveCommand.Execute(null);
    }
}
