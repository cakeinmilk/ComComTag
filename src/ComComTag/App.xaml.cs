using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Data;
using System.Windows.Markup;
using ComComTag.Core;
using ComComTag.ViewModels;
using ComComTag.Views;

namespace ComComTag;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        // WPF shows dates the American way unless told to use the PC's region
        FrameworkElement.LanguageProperty.OverrideMetadata(typeof(FrameworkElement),
            new FrameworkPropertyMetadata(XmlLanguage.GetLanguage(CultureInfo.CurrentCulture.IetfLanguageTag)));

        var settings = AppSettings.Load();
        DispatcherUnhandledException += (_, args) =>
        {
            args.Handled = true;
            string log = Path.Combine(settings.DataFolder, "error.log");
            try
            {
                Directory.CreateDirectory(settings.DataFolder);
                File.AppendAllText(log, $"{DateTime.Now:s} {args.Exception}\n\n");
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* still show the message */ }
            if (MainWindow?.DataContext is MainViewModel vm) vm.Say($"Something went wrong: {args.Exception.Message}\nDetails are in {log}", StatusKind.Error);
            else
            {
                MessageBox.Show(args.Exception.Message, "ComComTag couldn't start", MessageBoxButton.OK, MessageBoxImage.Error);
                Shutdown(1);
            }
        };
        var main = new MainViewModel(settings);
        main.Options.ApplyTheme();
        MainWindow = new MainWindow { DataContext = main };
        MainWindow.Show();
        if (e.Args.Where(a => File.Exists(a) || Directory.Exists(a)).ToArray() is { Length: > 0 } paths) main.OpenDropped(paths);
    }
}

public class HideIf : IValueConverter
{
    public object Convert(object value, Type t, object p, CultureInfo c) => value is true ? Visibility.Collapsed : Visibility.Visible;
    public object ConvertBack(object value, Type t, object p, CultureInfo c) => throw new NotSupportedException();
}

public class Not : IValueConverter
{
    public object Convert(object value, Type t, object p, CultureInfo c) => value is not true;
    public object ConvertBack(object value, Type t, object p, CultureInfo c) => value is not true;
}
