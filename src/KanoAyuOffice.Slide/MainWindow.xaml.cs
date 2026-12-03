using System.ComponentModel;
using System.IO;
using System.Windows;
using KanoAyuOffice.UI.Controls;

namespace KanoAyuOffice.Slide;

public partial class MainWindow : Window
{
    private readonly string? _initialFilePath;

    public MainWindow() : this(null)
    {
    }

    public MainWindow(string? initialFilePath)
    {
        InitializeComponent();
        _initialFilePath = initialFilePath?.Trim().Trim('"');
        WindowBoundsHelper.FitToWorkArea(this, 1140, 640);
        Workspace.StateChanged += (_, _) => UpdateWindowTitle();
        Workspace.RequestOpenFile += (_, path) =>
        {
            if (File.Exists(path) && Workspace.ConfirmClose()) Workspace.LoadFile(path);
        };
        ContentRendered += OnInitialContentRendered;
        UpdateWindowTitle();
    }

    private void OnInitialContentRendered(object? sender, EventArgs e)
    {
        ContentRendered -= OnInitialContentRendered;
        if (!string.IsNullOrWhiteSpace(_initialFilePath) && File.Exists(_initialFilePath))
        {
            Workspace.LoadFile(_initialFilePath);
            UpdateWindowTitle();
        }
    }

    private void UpdateWindowTitle()
    {
        string dirty = Workspace.IsModified ? " *" : string.Empty;
        Title = $"{Workspace.DocumentTitle}{dirty} - KanoAyu PowerPoint v6.2";
    }

    private void OnWindowDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop) &&
            e.Data.GetData(DataFormats.FileDrop) is string[] files &&
            files.Length > 0 &&
            Workspace.ConfirmClose())
        {
            Workspace.LoadFile(files[0]);
        }
    }

    private void OnWindowClosing(object? sender, CancelEventArgs e)
    {
        if (!Workspace.ConfirmClose()) e.Cancel = true;
    }
}
