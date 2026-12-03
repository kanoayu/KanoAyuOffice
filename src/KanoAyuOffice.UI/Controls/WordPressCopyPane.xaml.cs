using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Built-in dockable WordPress Copy side panel providing one-click clean Gutenberg HTML, Markdown, and CF_HTML clipboard copy.
/// </summary>
public partial class WordPressCopyPane : UserControl
{
    private Func<(WordDocumentModel Doc, int ActiveBlockIndex)>? _docProvider;
    private bool _isInitializing = true;

    public event EventHandler? CloseRequested;

    public WordPressCopyPane()
    {
        InitializeComponent();
        _isInitializing = false;
    }

    public void BindDocumentProvider(Func<(WordDocumentModel Doc, int ActiveBlockIndex)> provider)
    {
        _docProvider = provider;
        RefreshPreview();
    }

    public void CopyQuick(bool entireDocument = true)
    {
        ExecuteCopy(entireDocument ? null : _docProvider?.Invoke().ActiveBlockIndex, entireDocument);
    }

    public void RefreshPreview()
    {
        if (_isInitializing || _docProvider == null || PreviewTextBox == null) return;

        var (doc, _) = _docProvider();
        WordPressCopyOptions opts = BuildOptionsFromUi();
        WordPressCopyResult result = WordPressCopyService.ConvertDocument(doc, opts);

        PreviewTextBox.Text = result.DisplayContent;
        StatCharsText.Text = $"文字数: {result.CharCount}";
        StatBlocksText.Text = $"ブロック数: {result.BlockCount}";
    }

    private WordPressCopyOptions BuildOptionsFromUi()
    {
        string fmtTag = (FormatCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "CleanHtml";
        Enum.TryParse<WordPressOutputFormat>(fmtTag, out var fmt);

        return new WordPressCopyOptions
        {
            ShiftHeadingsToH2 = ShiftHeadingsCheck?.IsChecked == true,
            RemoveEmptyBlocks = RemoveEmptyCheck?.IsChecked == true,
            KeepImages = KeepImagesCheck?.IsChecked == true,
            Format = fmt
        };
    }

    private void ExecuteCopy(int? singleBlockIndex, bool entireDocument)
    {
        if (_docProvider == null) return;

        var (doc, activeIdx) = _docProvider();
        WordPressCopyOptions opts = BuildOptionsFromUi();
        int? targetBlock = entireDocument ? null : (singleBlockIndex ?? activeIdx);
        WordPressCopyResult result = WordPressCopyService.ConvertDocument(doc, opts, targetBlock);

        if (string.IsNullOrWhiteSpace(result.DisplayContent))
        {
            ShowToast("コピーできるテキストが見つかりません。", isError: true);
            return;
        }

        CopyResultToClipboard(result, opts.Format);
        PreviewTextBox.Text = result.DisplayContent;
        StatCharsText.Text = $"文字数: {result.CharCount}";
        StatBlocksText.Text = $"ブロック数: {result.BlockCount}";
        ShowToast(entireDocument ? "文書全体を WordPress 用にコピーしました！" : "現在の段落を WordPress 用にコピーしました！", isError: false);
    }

    private static void CopyResultToClipboard(WordPressCopyResult result, WordPressOutputFormat format)
    {
        var data = new DataObject();
        data.SetData(DataFormats.UnicodeText, result.PlainContent);

        if (format == WordPressOutputFormat.CleanHtml && !string.IsNullOrEmpty(result.HtmlContent))
        {
            data.SetData(DataFormats.Html, WordPressCopyService.BuildWindowsCfHtml(result.HtmlContent));
        }

        Clipboard.SetDataObject(data, true);
    }

    private void ShowToast(string message, bool isError)
    {
        ToastText.Text = message;
        ToastBanner.Background = isError
            ? new SolidColorBrush(Color.FromRgb(254, 242, 242))
            : new SolidColorBrush(Color.FromRgb(236, 253, 245));
        ToastBanner.BorderBrush = isError
            ? new SolidColorBrush(Color.FromRgb(252, 165, 165))
            : new SolidColorBrush(Color.FromRgb(110, 231, 183));
        ToastText.Foreground = isError
            ? new SolidColorBrush(Color.FromRgb(153, 27, 27))
            : new SolidColorBrush(Color.FromRgb(6, 95, 70));
        ToastBanner.Visibility = Visibility.Visible;
    }

    private void OnCopySelectionClick(object sender, RoutedEventArgs e) => ExecuteCopy(null, entireDocument: false);
    private void OnCopyAllClick(object sender, RoutedEventArgs e) => ExecuteCopy(null, entireDocument: true);
    private void OnRefreshPreviewClick(object sender, RoutedEventArgs e) => RefreshPreview();
    private void OnOptionChanged(object sender, RoutedEventArgs e) => RefreshPreview();
    private void OnOptionChanged(object sender, SelectionChangedEventArgs e) => RefreshPreview();
    private void OnCloseClick(object sender, RoutedEventArgs e) => CloseRequested?.Invoke(this, EventArgs.Empty);
}
