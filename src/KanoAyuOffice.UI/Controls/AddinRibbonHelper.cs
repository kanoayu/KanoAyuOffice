using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.VBA;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Shared helper for rendering registered Office add-in buttons into workspace Ribbon tabs and executing VBA add-ins.
/// </summary>
public static class AddinRibbonHelper
{
    public static void PopulateButtons(
        StackPanel? panel,
        OfficeHostKind host,
        Style? buttonStyle,
        Action<OfficeAddinEntry, OfficeAddinCommandModel?> onLaunch)
    {
        if (panel == null) return;

        panel.Children.Clear();
        List<OfficeAddinEntry> addins = OfficeAddinManager.GetAddinsForHost(host, enabledOnly: true);
        if (addins.Count == 0)
        {
            panel.Children.Add(new TextBlock
            {
                Text = "「アドインの管理...」から追加またはOffice取込できます",
                FontSize = 11,
                Foreground = new SolidColorBrush(Color.FromRgb(0x6B, 0x72, 0x80)),
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(4, 0, 0, 0)
            });
            return;
        }

        foreach (OfficeAddinEntry entry in addins)
        {
            AddEntryButtons(panel, entry, buttonStyle, onLaunch);
        }
    }

    private static void AddEntryButtons(
        StackPanel panel,
        OfficeAddinEntry entry,
        Style? buttonStyle,
        Action<OfficeAddinEntry, OfficeAddinCommandModel?> onLaunch)
    {
        if (entry.Commands.Count == 0)
        {
            panel.Children.Add(CreateRibbonButton(entry.Name, entry.Description, buttonStyle, () => onLaunch(entry, null)));
            return;
        }

        foreach (OfficeAddinCommandModel cmd in entry.Commands)
        {
            string label = string.IsNullOrWhiteSpace(cmd.Label) ? entry.Name : cmd.Label;
            string tip = string.IsNullOrWhiteSpace(cmd.Tooltip) ? entry.Name : cmd.Tooltip;
            OfficeAddinCommandModel capturedCmd = cmd;
            panel.Children.Add(CreateRibbonButton(label, tip, buttonStyle, () => onLaunch(entry, capturedCmd)));
        }
    }

    private static Button CreateRibbonButton(string label, string tooltip, Style? buttonStyle, Action onClick)
    {
        var btn = new Button
        {
            Content = label,
            ToolTip = string.IsNullOrWhiteSpace(tooltip) ? label : tooltip,
            Margin = new Thickness(0, 0, 4, 0)
        };

        if (buttonStyle != null) btn.Style = buttonStyle;

        btn.Click += (_, _) => onClick();
        return btn;
    }

    public static bool TryRunVbaAddin(OfficeAddinEntry entry, Action<List<VbaModuleModel>> execute)
    {
        List<VbaModuleModel> modules = OfficeAddinManager.ExtractVbaModulesFromFile(entry.SourcePath);
        if (modules.Count == 0)
        {
            MessageBox.Show(
                $"アドイン「{entry.Name}」内に実行可能なマクロモジュールが見つかりませんでした。\n(ワークシート関数/UDFアドインの場合は数式から直接利用できます)",
                "Office アドイン",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
            return false;
        }

        try
        {
            execute(modules);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"VBA アドイン実行エラー:\n{ex.Message}", "Office アドイン", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
    }

    public static async Task OpenManagerAsync(
        DependencyObject ownerHost,
        OfficeHostKind host,
        Action refreshButtons,
        Func<OfficeAddinEntry, Task> onLaunch)
    {
        var dlg = new AddinManagerDialog(host)
        {
            Owner = Window.GetWindow(ownerHost)
        };
        dlg.ShowDialog();

        refreshButtons();

        if (dlg.SelectedToLaunch != null)
        {
            await onLaunch(dlg.SelectedToLaunch);
        }
    }
}
