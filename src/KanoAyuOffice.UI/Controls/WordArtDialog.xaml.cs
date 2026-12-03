using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.Word;
using KanoAyuOffice.Core.Word.Layout;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Vector FrameworkElement rendering a WordArtLayout via DocumentPageCanvas.RenderWordArtCore.
/// </summary>
public sealed class WordArtCanvasElement : FrameworkElement
{
    public WordArtLayout? LayoutModel { get; private set; }

    public void UpdatePreview(WordWordArtModel model, double fontSizeOverridePt = 0)
    {
        double sz = fontSizeOverridePt > 0 ? fontSizeOverridePt : model.FontSizePt;
        LayoutModel = new WordArtLayout
        {
            Text = string.IsNullOrWhiteSpace(model.Text) ? "KanoAyuOffice" : model.Text,
            Preset = model.Preset,
            FontSizePt = sz,
            FontFamily = model.FontFamily,
            FillColorHex = model.FillColorHex,
            OutlineColorHex = model.OutlineColorHex,
            OutlineThicknessPt = model.OutlineThicknessPt,
            HasShadow = model.HasShadow,
            Alignment = model.Alignment
        };

        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        base.OnRender(dc);
        if (LayoutModel == null) return;

        double w = ActualWidth > 10 ? ActualWidth : 200;
        double h = ActualHeight > 10 ? ActualHeight : 60;
        double fontPx = LayoutModel.FontSizePt * (96.0 / 72.0);
        var tf = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(LayoutModel.FontFamily) ? "Yu Gothic UI" : LayoutModel.FontFamily),
            FontStyles.Normal,
            FontWeights.ExtraBold,
            FontStretches.Normal);
        var ft = new FormattedText(LayoutModel.Text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, fontPx, Brushes.Black, 1.0);

        LayoutModel.X = Math.Max(0, (w - (ft.Width + 16)) / 2.0);
        LayoutModel.Y = Math.Max(0, (h - (ft.Height + 12)) / 2.0);
        DocumentPageCanvas.RenderWordArtCore(dc, LayoutModel);
    }
}

/// <summary>
/// Interactive 12-style Office WordArt Gallery dialog with live vector preview.
/// </summary>
public partial class WordArtDialog : Window
{
    private sealed record PresetMeta(WordArtPresetKind Preset, string Label, string FillHex, string OutlineHex);

    private static readonly PresetMeta[] Presets =
    {
        new(WordArtPresetKind.Rainbow, "レインボー", "2563EB", "1E3A8A"),
        new(WordArtPresetKind.Gold3D, "ゴールド立体", "F59E0B", "78350F"),
        new(WordArtPresetKind.NeonBlue, "ネオンブルー", "38BDF8", "0EA5E9"),
        new(WordArtPresetKind.ArchWave, "アーチ曲線", "3B82F6", "1E3A8A"),
        new(WordArtPresetKind.SilverOutline, "シルバー枠", "CBD5E1", "334155"),
        new(WordArtPresetKind.FireSunset, "サンセット", "F97316", "991B1B"),
        new(WordArtPresetKind.EmeraldGlow, "エメラルド", "10B981", "064E3B"),
        new(WordArtPresetKind.RoyalPurple, "ロイヤル紫", "9333EA", "3B0764"),
        new(WordArtPresetKind.ClassicOutline, "白抜クラシック", "FFFFFF", "1E40AF"),
        new(WordArtPresetKind.ShadowBlack, "ブラック立体", "0F172A", "CBD5E1"),
        new(WordArtPresetKind.SakuraPink, "サクラピンク", "F472B6", "831843"),
        new(WordArtPresetKind.OceanWave, "オーシャン波", "0284C7", "0F766E")
    };

    private readonly List<Border> _tileBorders = new();
    private bool _isInitializing = true;
    private WordArtPresetKind _selectedPreset = WordArtPresetKind.Rainbow;

    public WordWordArtModel ResultModel { get; private set; } = new();

    public WordArtDialog(string initialText = "KanoAyuOffice")
    {
        InitializeComponent();
        WindowBoundsHelper.FitToWorkArea(this, 680, 540);

        TextInputBox.Text = string.IsNullOrWhiteSpace(initialText) ? "KanoAyuOffice" : initialText;
        FontCombo.SelectedIndex = 0;
        SizeCombo.SelectedIndex = 3;
        AlignCombo.SelectedIndex = 1;

        BuildGalleryTiles();
        _isInitializing = false;
        RefreshPreview();
        Loaded += (_, _) =>
        {
            TextInputBox.SelectAll();
            TextInputBox.Focus();
        };
    }

    private void BuildGalleryTiles()
    {
        GalleryGrid.Children.Clear();
        _tileBorders.Clear();

        for (int i = 0; i < Presets.Length; i++)
        {
            PresetMeta meta = Presets[i];
            var preview = new WordArtCanvasElement { Height = 38 };
            preview.UpdatePreview(new WordWordArtModel
            {
                Text = "Aaあ",
                Preset = meta.Preset,
                FontSizePt = 17,
                FillColorHex = meta.FillHex,
                OutlineColorHex = meta.OutlineHex,
                HasShadow = true
            }, 17);

            var stack = new StackPanel { Orientation = Orientation.Vertical };
            stack.Children.Add(preview);
            stack.Children.Add(new TextBlock
            {
                Text = meta.Label,
                FontSize = 10.5,
                HorizontalAlignment = HorizontalAlignment.Center,
                Foreground = new SolidColorBrush(Color.FromRgb(55, 65, 81)),
                Margin = new Thickness(0, 2, 0, 0)
            });

            var tile = new Border
            {
                Tag = meta.Preset,
                Child = stack,
                Margin = new Thickness(4),
                Padding = new Thickness(6, 5, 6, 5),
                CornerRadius = new CornerRadius(6),
                BorderThickness = new Thickness(1.5),
                Cursor = Cursors.Hand,
                Background = Brushes.White
            };

            tile.MouseLeftButtonDown += (_, _) =>
            {
                _selectedPreset = meta.Preset;
                UpdateTileSelection();
                RefreshPreview();
            };

            _tileBorders.Add(tile);
            GalleryGrid.Children.Add(tile);
        }

        UpdateTileSelection();
    }

    private void UpdateTileSelection()
    {
        var activeBorder = new SolidColorBrush(Color.FromRgb(24, 90, 189));
        var activeBg = new SolidColorBrush(Color.FromRgb(239, 246, 255));
        var idleBorder = new SolidColorBrush(Color.FromRgb(226, 232, 240));

        foreach (var tile in _tileBorders)
        {
            bool selected = tile.Tag is WordArtPresetKind p && p == _selectedPreset;
            tile.BorderBrush = selected ? activeBorder : idleBorder;
            tile.BorderThickness = new Thickness(selected ? 2.2 : 1.0);
            tile.Background = selected ? activeBg : Brushes.White;
        }
    }

    private void OnOptionChanged(object sender, EventArgs e)
    {
        if (_isInitializing) return;
        RefreshPreview();
    }

    private WordWordArtModel BuildModelFromUi()
    {
        PresetMeta meta = Array.Find(Presets, p => p.Preset == _selectedPreset) ?? Presets[0];
        string font = (FontCombo.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Yu Gothic UI";
        double fontSize = double.TryParse((SizeCombo.SelectedItem as ComboBoxItem)?.Content?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double sz) ? sz : 32.0;

        string alignTag = (AlignCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "Center";
        Enum.TryParse<TextAlignmentKind>(alignTag, out var align);

        return new WordWordArtModel
        {
            Text = string.IsNullOrWhiteSpace(TextInputBox.Text) ? "WordArt" : TextInputBox.Text,
            Preset = _selectedPreset,
            FontFamily = font,
            FontSizePt = fontSize,
            FillColorHex = meta.FillHex,
            OutlineColorHex = meta.OutlineHex,
            OutlineThicknessPt = _selectedPreset == WordArtPresetKind.ClassicOutline ? 2.0 : 1.4,
            HasShadow = ShadowCheck.IsChecked == true,
            Alignment = align
        };
    }

    private void RefreshPreview()
    {
        if (_isInitializing || LivePreviewCanvas == null) return;

        WordWordArtModel model = BuildModelFromUi();
        double previewSize = Math.Min(36.0, model.FontSizePt);
        LivePreviewCanvas.UpdatePreview(model, previewSize);
    }

    private void OnInsertClick(object sender, RoutedEventArgs e)
    {
        ResultModel = BuildModelFromUi();
        DialogResult = true;
    }

    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
