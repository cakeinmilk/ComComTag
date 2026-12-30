using System.IO;
using System.Windows;
using System.Windows.Controls;
using ComComTag.ViewModels;

namespace ComComTag.Views;

public partial class CoverEditor : UserControl
{
    public CoverEditor() => InitializeComponent();

    private static string? Picture(DragEventArgs e) =>
        (e.Data.GetData(DataFormats.FileDrop) as string[])?.FirstOrDefault(f => CoverLoader.Extensions.Contains(Path.GetExtension(f).ToLowerInvariant()));

    private void OnDragOver(object sender, DragEventArgs e)
    {
        if (Picture(e) is null) return; // a folder of MP3s: let the window have it
        e.Effects = DragDropEffects.Copy;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (Picture(e) is not { } file) return;
        ((CoverViewModel)DataContext).ChooseFile(file);
        e.Handled = true;
    }
}
