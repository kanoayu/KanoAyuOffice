using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.UI.Controls;

public partial class FileAssociationDialog : Window
{
    private readonly List<(FileAssociationDescriptor Desc, CheckBox Box)> _checkItems = new();

    public FileAssociationDialog()
    {
        InitializeComponent();
        BuildExtensionCheckboxes();
        UpdateExePreview();
    }

    private void BuildExtensionCheckboxes()
    {
        HashSet<string> current = FileAssociationService.GetAssociatedExtensions();

        foreach (FileAssociationDescriptor desc in FileAssociationService.SupportedExtensions)
        {
            bool isBound = current.Contains(desc.Extension);
            string suffix = isBound ? " [登録済]" : string.Empty;
            var cb = new CheckBox
            {
                Content = $"{desc.Extension}  {desc.Description.Split('(')[0].Trim()}{suffix}",
                IsChecked = isBound,
                Margin = new Thickness(0, 0, 0, 7),
                FontSize = 12,
                Tag = desc.Extension
            };

            _checkItems.Add((desc, cb));

            Panel target = desc.Kind switch
            {
                DocumentKind.ExcelWorkbook => ExcelExtPanel,
                DocumentKind.PowerPointPresentation => SlideExtPanel,
                _ => WordExtPanel
            };
            target.Children.Add(cb);
        }

        StatusText.Text = $"現在の関連付け数: {current.Count} 件";
    }

    private AssociationAppMode SelectedMode =>
        StandaloneModeRadio?.IsChecked == true ? AssociationAppMode.StandaloneApps : AssociationAppMode.SuiteTabs;

    private void OnModeChanged(object sender, RoutedEventArgs e) => UpdateExePreview();

    private void UpdateExePreview()
    {
        if (ExePreviewText == null)
        {
            return;
        }

        if (SelectedMode == AssociationAppMode.SuiteTabs)
        {
            string exe = FileAssociationService.ResolveExecutablePath(DocumentKind.WordDocument, AssociationAppMode.SuiteTabs);
            ExePreviewText.Text = $"実行先: {exe}";
            return;
        }

        string w = FileAssociationService.ResolveExecutablePath(DocumentKind.WordDocument, AssociationAppMode.StandaloneApps);
        ExePreviewText.Text = $"実行先: {System.IO.Path.GetDirectoryName(w)}\\KanoAyuOffice.Writer / Calc / Slide.exe";
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _checkItems) item.Box.IsChecked = true;
    }

    private void OnSelectOoxmlClick(object sender, RoutedEventArgs e)
    {
        var primary = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm" };
        foreach (var item in _checkItems)
        {
            item.Box.IsChecked = primary.Contains(item.Desc.Extension);
        }
    }

    private void OnClearChecksClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _checkItems) item.Box.IsChecked = false;
    }

    private void OnApplyClick(object sender, RoutedEventArgs e)
    {
        try
        {
            var chosen = _checkItems.Where(x => x.Box.IsChecked == true).Select(x => x.Desc.Extension).ToList();
            int count = FileAssociationService.ApplyAssociations(chosen, SelectedMode);
            RefreshBadges();
            StatusText.Text = $"関連付けを適用しました ({count} 拡張子)。";
            MessageBox.Show(
                $"{count} 個の拡張子を関連付けました。\n※ Windows 11 で既定アプリが切り替わらない場合は「Windows の既定のアプリ設定を開く」から KanoAyuOffice を選択してください。",
                "ファイル関連付け設定",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"関連付けの適用エラー:\n{ex.Message}", "ファイル関連付け設定", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnRemoveAllClick(object sender, RoutedEventArgs e)
    {
        var confirm = MessageBox.Show("KanoAyuOffice のファイル関連付けをすべて解除し、元の設定へ戻しますか？", "関連付け解除", MessageBoxButton.YesNo, MessageBoxImage.Question);
        if (confirm != MessageBoxResult.Yes)
        {
            return;
        }

        FileAssociationService.RemoveAllAssociations();
        foreach (var item in _checkItems) item.Box.IsChecked = false;
        RefreshBadges();
        StatusText.Text = "すべての関連付けを解除しました。";
    }

    private void OnOpenWinSettingsClick(object sender, RoutedEventArgs e)
    {
        try
        {
            Process.Start(new ProcessStartInfo("ms-settings:defaultapps") { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show($"設定画面を開けませんでした:\n{ex.Message}", "ファイル関連付け設定", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void RefreshBadges()
    {
        HashSet<string> current = FileAssociationService.GetAssociatedExtensions();
        foreach (var item in _checkItems)
        {
            bool isBound = current.Contains(item.Desc.Extension);
            string suffix = isBound ? " [登録済]" : string.Empty;
            item.Box.Content = $"{item.Desc.Extension}  {item.Desc.Description.Split('(')[0].Trim()}{suffix}";
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
