using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using Microsoft.Win32;

namespace KanoAyuOffice.UI.Controls;

public partial class VersionHistoryDialog : Window
{
    private readonly string _filePath;
    private readonly DocumentKind _docKind;
    private readonly string _currentStats;
    private readonly string _currentSummaryText;
    private readonly string? _password;
    private readonly Func<bool>? _saveBeforeSnapshot;

    public bool RestoredVersion { get; private set; }

    public VersionHistoryDialog(
        string filePath,
        DocumentKind docKind,
        string currentStats,
        string currentSummaryText,
        string? password = null,
        Func<bool>? saveBeforeSnapshot = null)
    {
        InitializeComponent();
        _filePath = filePath;
        _docKind = docKind;
        _currentStats = currentStats;
        _currentSummaryText = currentSummaryText;
        _password = password;
        _saveBeforeSnapshot = saveBeforeSnapshot;

        FilePathText.Text = string.IsNullOrWhiteSpace(filePath)
            ? "ファイル: （未保存のドキュメント — 先に保存してください）"
            : $"ファイル: {filePath}";

        RefreshList();
    }

    private void RefreshList()
    {
        var versions = DocumentHistoryService.GetVersions(_filePath);
        VersionListBox.ItemsSource = versions;
        CountHeaderText.Text = $"保存済みバージョン ({versions.Count} 件)";

        if (versions.Count > 0)
        {
            VersionListBox.SelectedIndex = 0;
        }
        else
        {
            DiffSummaryBox.Text = string.IsNullOrWhiteSpace(_filePath)
                ? "一度ドキュメントを保存すると、バージョン履歴が自動で記録されます。"
                : "このドキュメントの履歴はまだありません。「＋ コメント付きで履歴記録」または上書き保存で記録されます。";
            PreviewContentBox.Text = string.Empty;
            SetActionsState(ButtonAccessKind.Disabled);
        }
    }

    private void OnVersionSelected(object sender, SelectionChangedEventArgs e)
    {
        if (VersionListBox.SelectedItem is not DocumentVersionEntry entry)
        {
            SetActionsState(ButtonAccessKind.Disabled);
            return;
        }

        SetActionsState(ButtonAccessKind.Enabled);
        string snapPath = DocumentHistoryService.GetSnapshotPath(_filePath, entry);
        VersionDiffReport diff = DocumentHistoryService.BuildDiffSummary(snapPath, _docKind, _currentSummaryText, _password);
        DiffSummaryBox.Text = diff.DiffSummary;
        PreviewContentBox.Text = diff.SnapshotPreview;
    }

    private void OnRecordManualClick(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_filePath) || !File.Exists(_filePath))
        {
            if (_saveBeforeSnapshot == null || !_saveBeforeSnapshot())
            {
                MessageBox.Show("履歴を記録するには、先にドキュメントを保存してください。", "バージョン履歴", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
        }
        else if (_saveBeforeSnapshot != null)
        {
            _saveBeforeSnapshot();
        }

        string note = string.IsNullOrWhiteSpace(CommentInputBox.Text) ? "手動チェックポイント" : CommentInputBox.Text.Trim();
        DocumentHistoryService.RecordVersion(_filePath, _docKind, _currentStats, note, HistorySnapshotKind.ManualCheckpoint);
        StatusBannerText.Text = $"スナップショットを記録しました: {note}";
        RefreshList();
    }

    private void OnRestoreSelectedClick(object sender, RoutedEventArgs e)
    {
        if (VersionListBox.SelectedItem is not DocumentVersionEntry entry)
        {
            return;
        }

        var confirm = MessageBox.Show(
            $"選択したバージョン ({entry.TimestampText} / {entry.Comment}) に復元しますか？\n※ 現在のファイルは自動的に「復元前バックアップ」として履歴に保存されます。",
            "バージョンの復元",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question);

        if (confirm != MessageBoxResult.Yes)
        {
            return;
        }

        if (DocumentHistoryService.RestoreVersion(_filePath, entry.VersionId, _currentStats))
        {
            RestoredVersion = true;
            DialogResult = true;
        }
    }

    private void OnExportSelectedClick(object sender, RoutedEventArgs e)
    {
        if (VersionListBox.SelectedItem is not DocumentVersionEntry entry)
        {
            return;
        }

        string ext = Path.GetExtension(_filePath);
        string baseName = Path.GetFileNameWithoutExtension(_filePath);
        var sfd = new SaveFileDialog
        {
            FileName = $"{baseName}_{entry.Timestamp:yyyyMMdd_HHmmss}{ext}",
            Filter = $"同じ形式 (*{ext})|*{ext}|すべて (*.*)|*.*"
        };

        if (sfd.ShowDialog() != true)
        {
            return;
        }

        if (DocumentHistoryService.ExportVersion(_filePath, entry.VersionId, sfd.FileName))
        {
            StatusBannerText.Text = $"エクスポート完了: {Path.GetFileName(sfd.FileName)}";
        }
    }

    private void OnDeleteSelectedClick(object sender, RoutedEventArgs e)
    {
        if (VersionListBox.SelectedItem is not DocumentVersionEntry entry)
        {
            return;
        }

        DocumentHistoryService.DeleteVersion(_filePath, entry.VersionId);
        RefreshList();
    }

    private void OnClearAllClick(object sender, RoutedEventArgs e)
    {
        var res = MessageBox.Show("このドキュメントのすべてのバージョン履歴を削除しますか？", "履歴の削除", MessageBoxButton.YesNo, MessageBoxImage.Warning);
        if (res != MessageBoxResult.Yes)
        {
            return;
        }

        DocumentHistoryService.ClearHistory(_filePath);
        RefreshList();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();

    private enum ButtonAccessKind
    {
        Enabled,
        Disabled
    }

    private void SetActionsState(ButtonAccessKind state)
    {
        bool active = state == ButtonAccessKind.Enabled;
        RestoreBtn.IsEnabled = active;
        ExportBtn.IsEnabled = active;
        DeleteBtn.IsEnabled = active;
    }
}
