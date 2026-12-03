using System;
using System.Windows;
using System.Windows.Controls;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.UI.Controls;

public partial class BackstageView : UserControl
{
    public event EventHandler? CloseBackstageRequested;
    public event EventHandler? NewRequested;
    public event EventHandler? OpenRequested;
    public event EventHandler<string>? OpenRecentRequested;
    public event EventHandler? SaveRequested;
    public event EventHandler? SaveAsRequested;
    public event EventHandler? PrintRequested;
    public event EventHandler? ExportRequested;
    public event EventHandler? PasswordProtectRequested;
    public event EventHandler? VersionHistoryRequested;

    private string _lastCurrentPath = string.Empty;
    private string _lastStatsSummary = string.Empty;
    private string _lastProtectionLabel = "保護状態: パスワードなし";

    public BackstageView()
    {
        InitializeComponent();
        RefreshRecentList();
    }

    public void RefreshRecentList(string currentPath = "", string statsSummary = "", string protectionLabel = "")
    {
        _lastCurrentPath = currentPath;
        _lastStatsSummary = statsSummary;
        _lastProtectionLabel = string.IsNullOrWhiteSpace(protectionLabel) ? "保護状態: パスワードなし" : protectionLabel;

        var settings = RecentFilesService.Load();
        RecentListControl.ItemsSource = settings.RecentFiles;
        InfoPathText.Text = string.IsNullOrWhiteSpace(currentPath) ? "パス: （新規ドキュメント・未保存）" : $"パス: {currentPath}";
        InfoStatsText.Text = string.IsNullOrWhiteSpace(statsSummary) ? "詳細情報なし" : statsSummary;
        if (InfoProtectionText != null) InfoProtectionText.Text = _lastProtectionLabel;
        HomePanel.Visibility = Visibility.Visible;
        InfoPanel.Visibility = Visibility.Collapsed;
    }

    private void OnBackClick(object sender, RoutedEventArgs e) => CloseBackstageRequested?.Invoke(this, EventArgs.Empty);

    private void OnShowHome(object sender, RoutedEventArgs e)
    {
        HeaderTitle.Text = "ホーム / 最近使ったファイル";
        HomePanel.Visibility = Visibility.Visible;
        InfoPanel.Visibility = Visibility.Collapsed;
    }

    private void OnShowInfo(object sender, RoutedEventArgs e)
    {
        HeaderTitle.Text = "文書情報";
        HomePanel.Visibility = Visibility.Collapsed;
        InfoPanel.Visibility = Visibility.Visible;
    }

    private void OnNewClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        NewRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnOpenClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        OpenRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnSaveClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        SaveRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnSaveAsClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        SaveAsRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        PrintRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnExportClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        ExportRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnPasswordProtectClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        PasswordProtectRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnVersionHistoryClick(object sender, RoutedEventArgs e)
    {
        CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
        VersionHistoryRequested?.Invoke(this, EventArgs.Empty);
    }

    private void OnFileAssocClick(object sender, RoutedEventArgs e)
    {
        var dlg = new FileAssociationDialog();
        PasswordDialog.AttachSafeOwner(dlg, this);
        dlg.ShowDialog();
    }

    private void OnOpenRecentItemClick(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.Tag is string path)
        {
            CloseBackstageRequested?.Invoke(this, EventArgs.Empty);
            OpenRecentRequested?.Invoke(this, path);
        }
    }

    private void OnRemoveRecentItemClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string path) return;

        RecentFilesService.RemoveRecent(path);
        RefreshRecentList(_lastCurrentPath, _lastStatsSummary);
    }

    private void OnClearAllRecentClick(object sender, RoutedEventArgs e)
    {
        var res = MessageBox.Show("最近使用したファイルの履歴をすべて消去しますか？", "履歴の消去", MessageBoxButton.YesNo, MessageBoxImage.Question);
        if (res != MessageBoxResult.Yes) return;

        RecentFilesService.ClearRecent();
        RefreshRecentList(_lastCurrentPath, _lastStatsSummary);
    }
}
