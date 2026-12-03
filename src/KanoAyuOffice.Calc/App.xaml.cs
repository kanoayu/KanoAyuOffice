using System.Linq;
using System.Windows;

namespace KanoAyuOffice.Calc;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        var win = new MainWindow(e.Args.FirstOrDefault());
        win.Show();
    }
}
