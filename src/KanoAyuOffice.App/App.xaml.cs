using System.Windows;

namespace KanoAyuOffice.App;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        var win = new MainWindow(e.Args);
        win.Show();
    }
}
