using System.Text;
using System.Windows;
using System.Windows.Threading;

namespace OfficeToolkit;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        DispatcherUnhandledException += OnUnhandled;
        base.OnStartup(e);
    }

    static void OnUnhandled(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        MessageBox.Show("Erreur inattendue : " + e.Exception.Message, "Office Toolkit", MessageBoxButton.OK, MessageBoxImage.Error);
        e.Handled = true;
    }
}
