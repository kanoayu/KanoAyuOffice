using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.UI.Controls;
using KanoAyuOffice.UI.Workspaces;
using Microsoft.Win32;

namespace KanoAyuOffice.App;

public partial class MainWindow : Window
{
    private sealed class DocumentTabEntry
    {
        public IDocumentWorkspace Workspace { get; }
        public UserControl Control { get; }

        public DocumentTabEntry(IDocumentWorkspace ws, UserControl ctrl)
        {
            Workspace = ws;
            Control = ctrl;
        }
    }

    private readonly List<DocumentTabEntry> _tabs = new();
    private readonly string[] _startupArgs;
    private DocumentTabEntry? _activeTab;

    public MainWindow() : this(Array.Empty<string>())
    {
    }

    public MainWindow(string[] args)
    {
        InitializeComponent();
        _startupArgs = args ?? Array.Empty<string>();
        WindowBoundsHelper.FitToWorkArea(this, 1160, 640);
        RefreshRecentList();
        ContentRendered += OnMainContentRendered;
    }

    private void OnMainContentRendered(object? sender, EventArgs e)
    {
        ContentRendered -= OnMainContentRendered;
        foreach (string rawArg in _startupArgs)
        {
            string clean = rawArg.Trim().Trim('"');
            if (!string.IsNullOrWhiteSpace(clean) && File.Exists(clean))
            {
                OpenFileInNewTab(clean);
            }
        }
    }

    private void RefreshRecentList()
    {
        var all = RecentFilesService.Load().RecentFiles;
        string q = RecentSearchBox?.Text?.Trim() ?? string.Empty;
        RecentFilesControl.ItemsSource = string.IsNullOrEmpty(q)
            ? all
            : all.Where(r => r.FileName.Contains(q, StringComparison.OrdinalIgnoreCase) || r.FilePath.Contains(q, StringComparison.OrdinalIgnoreCase)).ToList();
    }

    private void OnRecentSearchChanged(object sender, TextChangedEventArgs e) => RefreshRecentList();

    private void OnHomeTabClick(object sender, RoutedEventArgs e)
    {
        _activeTab = null;
        ShowActiveView();
    }

    private void OnPlusMenuClick(object sender, RoutedEventArgs e)
    {
        if (NewTabPlusBtn.ContextMenu != null)
        {
            NewTabPlusBtn.ContextMenu.PlacementTarget = NewTabPlusBtn;
            NewTabPlusBtn.ContextMenu.IsOpen = true;
        }
    }

    private void OnWordCardMouseUp(object sender, MouseButtonEventArgs e) => OpenNewWorkspaceTab(DocumentKind.WordDocument);
    private void OnExcelCardMouseUp(object sender, MouseButtonEventArgs e) => OpenNewWorkspaceTab(DocumentKind.ExcelWorkbook);
    private void OnSlideCardMouseUp(object sender, MouseButtonEventArgs e) => OpenNewWorkspaceTab(DocumentKind.PowerPointPresentation);

    private void OnNewWordMenu(object sender, RoutedEventArgs e) => OpenNewWorkspaceTab(DocumentKind.WordDocument);
    private void OnNewExcelMenu(object sender, RoutedEventArgs e) => OpenNewWorkspaceTab(DocumentKind.ExcelWorkbook);
    private void OnNewSlideMenu(object sender, RoutedEventArgs e) => OpenNewWorkspaceTab(DocumentKind.PowerPointPresentation);

    private void OnFileAssocMenu(object sender, RoutedEventArgs e)
    {
        var dlg = new FileAssociationDialog();
        PasswordDialog.AttachSafeOwner(dlg, this);
        dlg.ShowDialog();
    }

    private void OnOpenAnyFileMenu(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog
        {
            Filter = "対応するすべてのOfficeファイル (*.docx;*.docm;*.dotx;*.doc;*.rtf;*.jtd;*.jfw;*.xlsx;*.xlsm;*.xltx;*.xls;*.wk1;*.wk3;*.123;*.csv;*.pptx;*.pptm;*.potx;*.ppt)|*.docx;*.docm;*.dotx;*.doc;*.rtf;*.jtd;*.jtt;*.jfw;*.jsw;*.txt;*.xlsx;*.xlsm;*.xltx;*.xls;*.wk1;*.wk3;*.wk4;*.123;*.wks;*.csv;*.tsv;*.pptx;*.pptm;*.potx;*.ppt|すべて (*.*)|*.*",
            Multiselect = true,
            Title = "KanoAyuOffice で開く"
        };
        if (ofd.ShowDialog() != true) return;
        foreach (string f in ofd.FileNames)
        {
            OpenFileInNewTab(f);
        }
    }

    private void OnOpenRecentItem(object sender, RoutedEventArgs e)
    {
        if (sender is Button b && b.Tag is string path)
        {
            if (!File.Exists(path))
            {
                MessageBox.Show($"ファイルが見つかりません:\n{path}", "KanoAyuOffice", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            OpenFileInNewTab(path);
        }
    }

    private void OnRemoveRecentItem(object sender, RoutedEventArgs e)
    {
        if (sender is not Button b || b.Tag is not string path) return;

        RecentFilesService.RemoveRecent(path);
        RefreshRecentList();
    }

    private void OnClearAllRecentClick(object sender, RoutedEventArgs e)
    {
        var res = MessageBox.Show("最近使用したファイルの履歴をすべて消去しますか？", "履歴の消去", MessageBoxButton.YesNo, MessageBoxImage.Question);
        if (res != MessageBoxResult.Yes) return;

        RecentFilesService.ClearRecent();
        RefreshRecentList();
    }

    private void OpenNewWorkspaceTab(DocumentKind kind)
    {
        var entry = CreateEntry(kind);
        _tabs.Add(entry);
        _activeTab = entry;
        ShowActiveView();
    }

    public void OpenFileInNewTab(string filePath)
    {
        if (!File.Exists(filePath)) return;

        var existing = _tabs.FirstOrDefault(t => string.Equals(t.Workspace.CurrentFilePath, filePath, StringComparison.OrdinalIgnoreCase));
        if (existing != null)
        {
            _activeTab = existing;
            ShowActiveView();
            return;
        }

        var kind = RecentFilesService.DetectDocumentKind(filePath);
        var entry = CreateEntry(kind);
        if (entry.Workspace.LoadFile(filePath))
        {
            _tabs.Add(entry);
            _activeTab = entry;
            ShowActiveView();
            RefreshRecentList();
        }
    }

    private DocumentTabEntry CreateEntry(DocumentKind kind)
    {
        UserControl ctrl = kind switch
        {
            DocumentKind.ExcelWorkbook => new ExcelWorkspaceControl(),
            DocumentKind.PowerPointPresentation => new SlideWorkspaceControl(),
            _ => new WordWorkspaceControl()
        };

        var ws = (IDocumentWorkspace)ctrl;
        var entry = new DocumentTabEntry(ws, ctrl);
        ws.StateChanged += (_, _) =>
        {
            RebuildTabStrip();
            UpdateWindowTitle();
        };
        ws.RequestOpenFile += (_, path) => OpenFileInNewTab(path);
        return entry;
    }

    private void CloseTab(DocumentTabEntry entry)
    {
        if (!entry.Workspace.ConfirmClose()) return;
        int idx = _tabs.IndexOf(entry);
        _tabs.Remove(entry);

        if (_activeTab == entry)
        {
            _activeTab = _tabs.Count > 0 ? _tabs[Math.Clamp(idx - 1, 0, _tabs.Count - 1)] : null;
        }

        ShowActiveView();
        RefreshRecentList();
    }

    private void ShowActiveView()
    {
        if (_activeTab == null)
        {
            HomeDashboardView.Visibility = Visibility.Visible;
            ActiveWorkspacePresenter.Visibility = Visibility.Collapsed;
            ActiveWorkspacePresenter.Content = null;
            RefreshRecentList();
        }
        else
        {
            HomeDashboardView.Visibility = Visibility.Collapsed;
            ActiveWorkspacePresenter.Content = _activeTab.Control;
            ActiveWorkspacePresenter.Visibility = Visibility.Visible;
        }

        RebuildTabStrip();
        UpdateWindowTitle();
    }

    private void UpdateWindowTitle()
    {
        if (_activeTab == null)
        {
            Title = "KanoAyuOffice Suite v6.2";
            return;
        }

        string dirty = _activeTab.Workspace.IsModified ? " *" : string.Empty;
        Title = $"{_activeTab.Workspace.DocumentTitle}{dirty} - KanoAyuOffice Suite v6.2";
    }

    private void RebuildTabStrip()
    {
        DocTabsPanel.Children.Clear();
        bool isHome = _activeTab == null;
        HomeTabBtn.Background = isHome ? new SolidColorBrush(Color.FromRgb(243, 243, 243)) : new SolidColorBrush(Color.FromRgb(51, 65, 85));
        HomeTabBtn.Foreground = isHome ? new SolidColorBrush(Color.FromRgb(30, 41, 59)) : Brushes.White;

        foreach (var tab in _tabs)
        {
            bool active = ReferenceEquals(tab, _activeTab);
            var (badgeTxt, badgeHex) = tab.Workspace.Kind switch
            {
                DocumentKind.ExcelWorkbook => ("X", "#107C41"),
                DocumentKind.PowerPointPresentation => ("P", "#C43E1C"),
                _ => ("W", "#185ABD")
            };

            var row = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            row.Children.Add(new Border
            {
                Width = 17,
                Height = 17,
                CornerRadius = new CornerRadius(3),
                Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(badgeHex)),
                Margin = new Thickness(0, 0, 6, 0),
                Child = new TextBlock { Text = badgeTxt, Foreground = Brushes.White, FontSize = 10, FontWeight = FontWeights.Bold, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center }
            });

            string label = tab.Workspace.DocumentTitle + (tab.Workspace.IsModified ? " ●" : string.Empty);
            row.Children.Add(new TextBlock
            {
                Text = label,
                MaxWidth = 160,
                TextTrimming = TextTrimming.CharacterEllipsis,
                VerticalAlignment = VerticalAlignment.Center,
                Foreground = active ? new SolidColorBrush(Color.FromRgb(17, 24, 39)) : Brushes.White,
                FontWeight = active ? FontWeights.SemiBold : FontWeights.Normal
            });

            var closeBtn = new Button
            {
                Content = "×",
                Width = 18,
                Height = 18,
                Margin = new Thickness(6, 0, 0, 0),
                Padding = new Thickness(0),
                Background = Brushes.Transparent,
                Foreground = active ? new SolidColorBrush(Color.FromRgb(107, 114, 128)) : new SolidColorBrush(Color.FromRgb(203, 213, 225)),
                BorderThickness = new Thickness(0),
                Cursor = Cursors.Hand
            };
            closeBtn.Click += (_, ev) => { ev.Handled = true; CloseTab(tab); };
            row.Children.Add(closeBtn);

            var pill = new Border
            {
                Background = active ? new SolidColorBrush(Color.FromRgb(243, 243, 243)) : new SolidColorBrush(Color.FromRgb(51, 65, 85)),
                CornerRadius = new CornerRadius(6, 6, 0, 0),
                Padding = new Thickness(10, 5, 8, 5),
                Margin = new Thickness(0, 0, 4, 0),
                Cursor = Cursors.Hand,
                Child = row
            };
            pill.MouseLeftButtonUp += (_, _) =>
            {
                _activeTab = tab;
                ShowActiveView();
            };

            DocTabsPanel.Children.Add(pill);
        }
    }

    private void OnWindowDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop) && e.Data.GetData(DataFormats.FileDrop) is string[] files)
        {
            foreach (string f in files)
            {
                OpenFileInNewTab(f);
            }
        }
    }

    private void OnWindowPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.W && _activeTab != null)
        {
            CloseTab(_activeTab);
            e.Handled = true;
        }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.Tab && _tabs.Count > 0)
        {
            int cur = _activeTab == null ? -1 : _tabs.IndexOf(_activeTab);
            _activeTab = _tabs[(cur + 1) % _tabs.Count];
            ShowActiveView();
            e.Handled = true;
        }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.S && _activeTab != null)
        {
            _activeTab.Workspace.Save();
            e.Handled = true;
        }
    }

    private void OnWindowClosing(object? sender, CancelEventArgs e)
    {
        foreach (var tab in _tabs.ToList())
        {
            _activeTab = tab;
            ShowActiveView();
            if (!tab.Workspace.ConfirmClose())
            {
                e.Cancel = true;
                return;
            }
        }
    }
}
