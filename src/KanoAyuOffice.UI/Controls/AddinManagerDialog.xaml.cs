using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using KanoAyuOffice.Core.Addins;
using Microsoft.Win32;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Dialog for browsing, installing, enabling, and launching Microsoft Office Web Add-ins and VBA add-ins.
/// </summary>
public partial class AddinManagerDialog : Window
{
    private readonly OfficeHostKind _hostKind;
    private bool _suppressToggle;

    public OfficeAddinEntry? SelectedToLaunch { get; private set; }

    public AddinManagerDialog(OfficeHostKind hostKind)
    {
        InitializeComponent();
        WindowBoundsHelper.FitToWorkArea(this, 760, 520);
        _hostKind = hostKind;
        RefreshList();
    }

    private void RefreshList()
    {
        _suppressToggle = true;
        try
        {
            List<OfficeAddinEntry> items = OfficeAddinManager.GetAddinsForHost(_hostKind);
            AddinsListControl.ItemsSource = items;
            InfoBanner.Text = items.Count > 0
                ? $"現在 {_hostKind} で利用可能なアドイン: {items.Count} 件"
                : $"現在 {_hostKind} 向けの外部アドインは未登録です。「追加」または「MS Office 登録済みを取り込む」を押してね！";
        }
        finally
        {
            _suppressToggle = false;
        }
    }

    private void OnInstallFileClick(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog
        {
            Filter = "Office アドイン (*.xml;*.xlam;*.dotm;*.ppam;*.xla)|*.xml;*.xlam;*.dotm;*.ppam;*.xla|Web アドイン manifest.xml (*.xml)|*.xml|VBA アドイン (*.xlam;*.dotm;*.ppam;*.xla)|*.xlam;*.dotm;*.ppam;*.xla"
        };
        if (ofd.ShowDialog() != true) return;

        try
        {
            OfficeAddinEntry entry = OfficeAddinManager.InstallFromFile(ofd.FileName);
            RefreshList();
            InfoBanner.Text = $"アドインをインストールしました: {entry.Name}";
        }
        catch (Exception ex)
        {
            MessageBox.Show($"読み込みエラー:\n{ex.Message}", "Office アドイン互換マネージャー", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnDiscoverClick(object sender, RoutedEventArgs e)
    {
        int count = OfficeAddinManager.DiscoverMicrosoftOfficeAddins();
        RefreshList();
        InfoBanner.Text = count > 0
            ? $"Microsoft Office から {count} 件のアドインを取り込みました！"
            : "Microsoft Office 側の登録済みアドインは見つかりませんでした（「ファイルから追加」で直接読み込めます）。";
    }

    private void OnToggleEnabled(object sender, RoutedEventArgs e)
    {
        if (_suppressToggle || sender is not CheckBox cb || cb.Tag is not string id) return;
        OfficeAddinManager.SetEnabled(id, cb.IsChecked == true);
    }

    private void OnLaunchClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not OfficeAddinEntry entry) return;
        SelectedToLaunch = entry;
        DialogResult = true;
    }

    private void OnRemoveClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string id) return;
        OfficeAddinManager.Remove(id);
        RefreshList();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
