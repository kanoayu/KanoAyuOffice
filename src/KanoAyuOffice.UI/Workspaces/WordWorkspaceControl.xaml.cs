using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using KanoAyuOffice.Core.Word;
using KanoAyuOffice.Core.Word.Layout;
using KanoAyuOffice.UI.Controls;
using Microsoft.Win32;
using Path = System.IO.Path;

namespace KanoAyuOffice.UI.Workspaces;

public enum WordViewModeKind
{
    PrintLayout,
    WebLayout,
    ReadMode,
    Draft
}

public partial class WordWorkspaceControl : UserControl, IDocumentWorkspace
{
    private WordDocumentModel _document = new();
    private string _currentFilePath = string.Empty;
    private bool _isModified;
    private bool _isInitializing = true;
    private WordViewModeKind _viewMode = WordViewModeKind.PrintLayout;
    private readonly UndoManager _undo = new();
    private FindReplaceDialog? _findDialog;

    private int _cursorBlockIdx;
    private int _cursorRunIdx;
    private int _cursorOffset;

    public DocumentKind Kind => DocumentKind.WordDocument;
    public string DocumentTitle => string.IsNullOrEmpty(_currentFilePath) ? _document.Title : Path.GetFileName(_currentFilePath);
    public string CurrentFilePath => _currentFilePath;
    public bool IsModified => _isModified;
    public WordViewModeKind ViewMode => _viewMode;

    public event EventHandler? StateChanged;
    public event EventHandler<string>? RequestOpenFile;

    private sealed record OutlineItem(string Label, int BlockIndex)
    {
        public override string ToString() => Label;
    }

    public WordWorkspaceControl()
    {
        InitializeComponent();
        EnsureInitialParagraph();
        FontFamilyCombo.SelectedIndex = 0;
        FontSizeCombo.SelectedIndex = 2;
        _isInitializing = false;
        _isModified = false;
        WordPressPane.BindDocumentProvider(() => (_document, _cursorBlockIdx));
        ProofreadPane.BindDocumentProvider(() => _document);
        ProofreadPane.DocumentMutated += (_, _) => MarkDirty();
        ProofreadPane.NavigateRequested += (_, loc) => NavigateToBlock(loc.BlockIndex, loc.CharOffset);
        AddinHostPane.AttachBridge(new WordAddinBridge(
            () => _document,
            () => _cursorBlockIdx,
            () => Dispatcher.Invoke(() => MarkDirty())));
        RefreshAddinRibbon();
        RefreshView();
        PreviewKeyDown += (_, ke) =>
        {
            if (ke.Key == Key.F7)
            {
                ToggleProofreadPane();
                ke.Handled = true;
            }
        };
        DocScrollViewer.SizeChanged += (_, _) =>
        {
            if (_viewMode == WordViewModeKind.WebLayout) RefreshView();
        };
        Loaded += (_, _) =>
        {
            DrawRuler();
            ImeInputBox.Focus();
        };
    }

    private void EnsureInitialParagraph()
    {
        if (_document.Blocks.Count == 0 && _document.Paragraphs.Count > 0)
        {
            foreach (var p in _document.Paragraphs) _document.Blocks.Add(p);
            foreach (var t in _document.Tables) _document.Blocks.Add(t);
            foreach (var i in _document.Images) _document.Blocks.Add(i);
            foreach (var s in _document.Shapes) _document.Blocks.Add(s);
            foreach (var w in _document.WordArts) _document.Blocks.Add(w);
        }

        if (_document.Blocks.Count == 0)
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { FontFamily = "Yu Gothic UI", FontSizePt = 11 });
            _document.Paragraphs.Add(p);
            _document.Blocks.Add(p);
        }
    }

    public void NewDocument()
    {
        if (!ConfirmClose()) return;
        _document = new WordDocumentModel { Title = "新規ドキュメント" };
        EnsureInitialParagraph();
        _currentFilePath = string.Empty;
        _isModified = false;
        _cursorBlockIdx = 0;
        _cursorRunIdx = 0;
        _cursorOffset = 0;
        RefreshView();
        NotifyStateChanged();
        StatusText.Text = "新規ドキュメントを作成しました。";
    }

    public bool LoadFile(string filePath)
    {
        if (!File.Exists(filePath)) return false;

        string? password = null;
        string promptError = string.Empty;

        while (true)
        {
            try
            {
                _document = WordDocumentIO.Load(filePath, password);
                EnsureInitialParagraph();
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                _currentFilePath = ext is ".dotx" or ".jtt" ? string.Empty : filePath;
                _isModified = false;
                _cursorBlockIdx = 0;
                _cursorRunIdx = 0;
                _cursorOffset = 0;

                SyncLayoutToggles();
                RecentFilesService.AddRecent(filePath, DocumentKind.WordDocument);
                RefreshView();
                NotifyStateChanged();
                string lockTag = string.IsNullOrEmpty(_document.DocumentPassword) ? string.Empty : " 🔒";
                StatusText.Text = $"読み込み完了: {Path.GetFileName(filePath)}{lockTag}";
                return true;
            }
            catch (OfficePasswordException pex) when (pex.Kind is PasswordErrorKind.PasswordRequired or PasswordErrorKind.InvalidPassword)
            {
                var dlg = new PasswordDialog(PasswordDialogMode.UnlockPrompt, Path.GetFileName(filePath), errorMessage: promptError);
                PasswordDialog.AttachSafeOwner(dlg, this);
                if (dlg.ShowDialog() != true)
                {
                    return false;
                }

                password = dlg.EnteredPassword;
                promptError = "パスワードが正しくありません。もう一度入力してください。";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"読み込みエラー:\n{ex.Message}", "KanoAyu Word", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
        }
    }

    public bool Save()
    {
        if (string.IsNullOrEmpty(_currentFilePath))
        {
            return SaveAs();
        }

        string ext = Path.GetExtension(_currentFilePath).ToLowerInvariant();
        if (ext is ".jfw" or ".jsw")
        {
            return SaveAs();
        }

        return SaveToPath(_currentFilePath);
    }

    public bool SaveAs()
    {
        var sfd = new SaveFileDialog
        {
            Filter = "Word 文書 (*.docx)|*.docx|マクロ有効文書 (*.docm)|*.docm|Word 97-2003 (*.doc)|*.doc|Word テンプレート (*.dotx)|*.dotx|リッチ テキスト (*.rtf)|*.rtf|一太郎形式 (*.jtd)|*.jtd|テキスト (*.txt)|*.txt",
            DefaultExt = ".docx",
            FileName = string.IsNullOrEmpty(_currentFilePath) ? "文書1.docx" : Path.GetFileName(_currentFilePath)
        };
        if (sfd.ShowDialog() != true) return false;
        return SaveToPath(sfd.FileName);
    }

    private bool SaveToPath(string path)
    {
        try
        {
            WordDocumentIO.Save(_document, path);
            _currentFilePath = path;
            _isModified = false;
            RecentFilesService.AddRecent(path, DocumentKind.WordDocument);
            DocumentHistoryService.RecordVersion(
                path,
                DocumentKind.WordDocument,
                BuildWordStatsSummary(),
                "上書き保存",
                HistorySnapshotKind.AutoOnSave);
            NotifyStateChanged();
            string lockTag = string.IsNullOrEmpty(_document.DocumentPassword) ? string.Empty : " 🔒暗号化済";
            StatusText.Text = $"保存しました: {Path.GetFileName(path)}{lockTag} ({DateTime.Now:HH:mm:ss})";
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"保存エラー:\n{ex.Message}", "KanoAyu Word", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
    }

    private string BuildWordStatsSummary()
    {
        int chars = _document.Paragraphs.Sum(p => p.FullText.Length);
        return $"段落 {_document.Paragraphs.Count} / 表 {_document.Tables.Count} / {chars} 文字";
    }

    private void SyncLayoutToggles()
    {
        if (TextHorizontalBtn != null) TextHorizontalBtn.IsChecked = !_document.Section.IsVerticalText;
        if (TextVerticalBtn != null) TextVerticalBtn.IsChecked = _document.Section.IsVerticalText;
        if (PageBorderToggle != null) PageBorderToggle.IsChecked = _document.Section.HasPageBorder;
    }

    public bool ConfirmClose()
    {
        if (!_isModified) return true;
        var res = MessageBox.Show($"'{DocumentTitle}' の変更内容を保存しますか？", "KanoAyu Word", MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
        if (res == MessageBoxResult.Yes) return Save();
        return res == MessageBoxResult.No;
    }

    private void NotifyStateChanged() => StateChanged?.Invoke(this, EventArgs.Empty);

    private void RefreshView()
    {
        DocumentLayout layout;
        bool continuous = _viewMode is WordViewModeKind.WebLayout or WordViewModeKind.Draft;

        if (continuous)
        {
            layout = CalculateContinuousLayout();
        }
        else
        {
            layout = LayoutEngine.CalculateLayout(_document);
        }

        PagesHost.Children.Clear();
        PagesHost.Margin = _viewMode == WordViewModeKind.WebLayout ? new Thickness(0) : new Thickness(24);

        for (int i = 0; i < layout.Pages.Count; i++)
        {
            var page = layout.Pages[i];
            if (continuous)
            {
                double minH = DocScrollViewer.ActualHeight > 120 ? DocScrollViewer.ActualHeight - 16 : 560;
                double contentBottom = page.Blocks.Count > 0 ? page.Blocks.Max(b => b.Y + b.Height) : 120;
                page.Height = Math.Max(minH, contentBottom + 36);
            }

            var canvas = new DocumentPageCanvas
            {
                PageData = page,
                HidePageChrome = continuous,
                WarmPaperBackground = _viewMode == WordViewModeKind.ReadMode,
                Margin = continuous ? new Thickness(0) : new Thickness(0, 0, 0, 18),
                Cursor = _viewMode == WordViewModeKind.ReadMode ? Cursors.Arrow : Cursors.IBeam
            };
            canvas.MouseLeftButtonDown += OnPageCanvasMouseDown;
            UpdateCaretOnCanvas(canvas, page);
            PagesHost.Children.Add(canvas);
        }

        int charCount = _document.Paragraphs.Sum(p => p.FullText.Length);
        string modeLabel = _viewMode switch
        {
            WordViewModeKind.WebLayout => "Web レイアウト",
            WordViewModeKind.ReadMode => "閲覧モード",
            WordViewModeKind.Draft => "下書き",
            _ => "印刷レイアウト"
        };
        string dirLabel = _document.Section.IsVerticalText ? " [縦書き]" : string.Empty;
        string gridLabel = _document.Section.GridMode switch
        {
            WordGridModeKind.Squared5mm => " [方眼紙5mm]",
            WordGridModeKind.Squared10mm => " [方眼紙10mm]",
            WordGridModeKind.Genko20x20 => " [原稿用紙400字]",
            WordGridModeKind.Genko20x10 => " [原稿用紙200字]",
            _ => string.Empty
        };
        string lockLabel = string.IsNullOrEmpty(_document.DocumentPassword) ? string.Empty : " | 🔒保護中";
        StatsText.Text = $"{modeLabel}{dirLabel}{gridLabel}  |  {layout.Pages.Count} ページ  |  {charCount} 文字  |  段落 {_document.Paragraphs.Count}{lockLabel}";
        RefreshOutline();
        DrawRuler();
        if (WordPressPane.Visibility == Visibility.Visible) WordPressPane.RefreshPreview();
        if (ProofreadPane.Visibility == Visibility.Visible) ProofreadPane.RefreshAnalysis();
    }

    private DocumentLayout CalculateContinuousLayout()
    {
        WordSectionModel origSection = _document.Section;
        double widthPx = _viewMode == WordViewModeKind.WebLayout
            ? (DocScrollViewer.ActualWidth > 120 ? DocScrollViewer.ActualWidth - 36 : 880)
            : 760;

        try
        {
            _document.Section = new WordSectionModel
            {
                PageWidthPt = Math.Max(620, widthPx) * 72.0 / 96.0,
                PageHeightPt = 50000,
                MarginLeftPt = 28,
                MarginRightPt = 28,
                MarginTopPt = 22,
                MarginBottomPt = 22
            };
            return LayoutEngine.CalculateLayout(_document);
        }
        finally
        {
            _document.Section = origSection;
        }
    }

    private void UpdateCaretOnCanvas(DocumentPageCanvas canvas, PageLayout page)
    {
        var paraLayout = page.Blocks.OfType<ParagraphLayout>().FirstOrDefault(p => p.SourceBlockIndex == _cursorBlockIdx);
        if (paraLayout == null) return;

        if (page.IsVerticalText)
        {
            double vx = paraLayout.Lines.FirstOrDefault()?.X ?? paraLayout.X;
            double vy = paraLayout.Y;
            double vw = paraLayout.Lines.FirstOrDefault()?.Width ?? 20;

            foreach (LineLayout col in paraLayout.Lines)
            {
                foreach (RunLayout r in col.Runs)
                {
                    if (r.SourceRunIndex == _cursorRunIdx &&
                        _cursorOffset >= r.SourceCharStart &&
                        _cursorOffset <= r.SourceCharStart + r.Text.Length)
                    {
                        int subLen = Math.Clamp(_cursorOffset - r.SourceCharStart, 0, r.Text.Length);
                        double adv = r.CharAdvancePx > 0 ? r.CharAdvancePx : Math.Max(10, r.FontSizePt * 96.0 / 72.0);
                        vx = r.X;
                        vy = r.Y + subLen * adv;
                        vw = r.Width;
                    }
                }
            }

            canvas.CursorPosition = new Rect(vx, vy, vw, 1.8);
            return;
        }

        double caretX = paraLayout.X;
        double caretY = paraLayout.Y;
        double caretH = 16;

        foreach (var line in paraLayout.Lines)
        {
            foreach (var r in line.Runs)
            {
                if (r.SourceRunIndex == _cursorRunIdx &&
                    _cursorOffset >= r.SourceCharStart &&
                    _cursorOffset <= r.SourceCharStart + r.Text.Length)
                {
                    int subLen = Math.Clamp(_cursorOffset - r.SourceCharStart, 0, r.Text.Length);
                    caretX = r.X + MeasureSubstringWidth(r, subLen);
                    caretY = r.Y;
                    caretH = r.Height;
                }
            }
        }

        canvas.CursorPosition = new Rect(caretX, caretY, 1.5, caretH);
    }

    private static double MeasureSubstringWidth(RunLayout run, int len)
    {
        if (len <= 0 || string.IsNullOrEmpty(run.Text)) return 0;
        var tf = new Typeface(new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Gothic UI" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);
        var ft = new FormattedText(run.Text.Substring(0, len), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, run.FontSizePt * 96.0 / 72.0, Brushes.Black, 1.0);
        return ft.WidthIncludingTrailingWhitespace;
    }

    private void OnPageCanvasMouseDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is DocumentPageCanvas canvas)
        {
            var hit = canvas.HitTestPoint(e.GetPosition(canvas));
            if (hit.HasValue && hit.Value.BlockIndex >= 0 && hit.Value.BlockIndex < _document.Blocks.Count)
            {
                _cursorBlockIdx = hit.Value.BlockIndex;
                _cursorRunIdx = hit.Value.RunIndex;
                _cursorOffset = hit.Value.CharOffset;

                if ((Keyboard.Modifiers & ModifierKeys.Control) != 0 &&
                    _document.Blocks[_cursorBlockIdx] is WordParagraphModel hp &&
                    _cursorRunIdx >= 0 && _cursorRunIdx < hp.Runs.Count &&
                    !string.IsNullOrWhiteSpace(hp.Runs[_cursorRunIdx].HyperlinkUrl))
                {
                    TryLaunchUrl(hp.Runs[_cursorRunIdx].HyperlinkUrl);
                }

                RefreshView();
            }
        }

        ImeInputBox.Focus();
    }

    private WordParagraphModel GetActiveParagraph()
    {
        EnsureInitialParagraph();
        if (_cursorBlockIdx >= 0 && _cursorBlockIdx < _document.Blocks.Count && _document.Blocks[_cursorBlockIdx] is WordParagraphModel p)
        {
            return p;
        }

        for (int i = 0; i < _document.Blocks.Count; i++)
        {
            if (_document.Blocks[i] is WordParagraphModel pm)
            {
                _cursorBlockIdx = i;
                return pm;
            }
        }

        var created = new WordParagraphModel();
        _document.Paragraphs.Add(created);
        _document.Blocks.Add(created);
        _cursorBlockIdx = _document.Blocks.Count - 1;
        return created;
    }

    private WordRunModel GetActiveRun(WordParagraphModel para)
    {
        if (para.Runs.Count == 0)
        {
            para.Runs.Add(new WordRunModel { FontFamily = "Yu Gothic UI", FontSizePt = 11 });
            _cursorRunIdx = 0;
            _cursorOffset = 0;
        }

        _cursorRunIdx = Math.Clamp(_cursorRunIdx, 0, para.Runs.Count - 1);
        return para.Runs[_cursorRunIdx];
    }

    private void MarkDirty()
    {
        _isModified = true;
        RefreshView();
        NotifyStateChanged();
    }

    private void OnImePreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        if (string.IsNullOrEmpty(e.Text) || e.Text == "\r" || e.Text == "\b") return;
        InsertTextAtCursor(e.Text);
        e.Handled = true;
    }

    private void InsertTextAtCursor(string text)
    {
        var para = GetActiveParagraph();
        var run = GetActiveRun(para);
        int idx = Math.Clamp(_cursorOffset, 0, run.Text.Length);
        run.Text = run.Text.Insert(idx, text);
        _cursorOffset = idx + text.Length;
        MarkDirty();
    }

    private void OnImePreviewKeyDown(object sender, KeyEventArgs e)
    {
        var para = GetActiveParagraph();
        var run = GetActiveRun(para);

        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            switch (e.Key)
            {
                case Key.B: OnToggleBold(sender, e); e.Handled = true; return;
                case Key.I: OnToggleItalic(sender, e); e.Handled = true; return;
                case Key.U: OnToggleUnderline(sender, e); e.Handled = true; return;
                case Key.S: Save(); e.Handled = true; return;
                case Key.F: OpenFindDialog(); e.Handled = true; return;
                case Key.Z: _undo.Undo(); MarkDirty(); e.Handled = true; return;
                case Key.Y: _undo.Redo(); MarkDirty(); e.Handled = true; return;
                case Key.C: OnCopyClick(sender, e); e.Handled = true; return;
                case Key.X: OnCutClick(sender, e); e.Handled = true; return;
                case Key.V: OnPasteClick(sender, e); e.Handled = true; return;
                case Key.K: OnInsertHyperlinkClick(sender, e); e.Handled = true; return;
            }
        }

        switch (e.Key)
        {
            case Key.Back:
                if (_cursorOffset > 0 && run.Text.Length > 0)
                {
                    int rem = Math.Clamp(_cursorOffset - 1, 0, run.Text.Length - 1);
                    run.Text = run.Text.Remove(rem, 1);
                    _cursorOffset = rem;
                    MarkDirty();
                }
                else if (_cursorBlockIdx > 0)
                {
                    MergeWithPreviousParagraph(para);
                }
                e.Handled = true;
                break;

            case Key.Enter:
                SplitParagraphAtCursor(para, run);
                e.Handled = true;
                break;

            case Key.Tab:
                InsertTextAtCursor("    ");
                e.Handled = true;
                break;

            case Key.Left:
                if (_document.Section.IsVerticalText) MoveToAdjacentParagraph(1);
                else if (_cursorOffset > 0) _cursorOffset--;
                RefreshView();
                e.Handled = true;
                break;

            case Key.Right:
                if (_document.Section.IsVerticalText) MoveToAdjacentParagraph(-1);
                else if (_cursorOffset < run.Text.Length) _cursorOffset++;
                RefreshView();
                e.Handled = true;
                break;

            case Key.Up:
                if (_document.Section.IsVerticalText)
                {
                    if (_cursorOffset > 0) _cursorOffset--;
                }
                else
                {
                    MoveToAdjacentParagraph(-1);
                }
                RefreshView();
                e.Handled = true;
                break;

            case Key.Down:
                if (_document.Section.IsVerticalText)
                {
                    if (_cursorOffset < run.Text.Length) _cursorOffset++;
                }
                else
                {
                    MoveToAdjacentParagraph(1);
                }
                RefreshView();
                e.Handled = true;
                break;

            case Key.Home:
                _cursorOffset = 0;
                RefreshView();
                e.Handled = true;
                break;

            case Key.End:
                _cursorOffset = run.Text.Length;
                RefreshView();
                e.Handled = true;
                break;
        }
    }

    private void SplitParagraphAtCursor(WordParagraphModel para, WordRunModel run)
    {
        int splitAt = Math.Clamp(_cursorOffset, 0, run.Text.Length);
        string tailText = run.Text.Substring(splitAt);
        run.Text = run.Text.Substring(0, splitAt);

        var newPara = new WordParagraphModel { Alignment = para.Alignment, IsBullet = para.IsBullet };
        newPara.Runs.Add(new WordRunModel
        {
            Text = tailText,
            FontFamily = run.FontFamily,
            FontSizePt = run.FontSizePt,
            IsBold = run.IsBold,
            IsItalic = run.IsItalic,
            TextColorHex = run.TextColorHex
        });

        int pIdx = _document.Paragraphs.IndexOf(para);
        _document.Paragraphs.Insert(pIdx >= 0 ? pIdx + 1 : _document.Paragraphs.Count, newPara);
        int bIdx = Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count);
        _document.Blocks.Insert(bIdx, newPara);
        _cursorBlockIdx = bIdx;
        _cursorRunIdx = 0;
        _cursorOffset = 0;
        MarkDirty();
    }

    private void MergeWithPreviousParagraph(WordParagraphModel curPara)
    {
        int prevIdx = _cursorBlockIdx - 1;
        while (prevIdx >= 0 && _document.Blocks[prevIdx] is not WordParagraphModel) prevIdx--;
        if (prevIdx < 0) return;

        var prevPara = (WordParagraphModel)_document.Blocks[prevIdx];
        int joinOffset = prevPara.Runs.LastOrDefault()?.Text.Length ?? 0;
        foreach (var r in curPara.Runs)
        {
            if (prevPara.Runs.Count > 0) prevPara.Runs[^1].Text += r.Text;
            else prevPara.Runs.Add(r);
        }

        _document.Blocks.Remove(curPara);
        _document.Paragraphs.Remove(curPara);
        _cursorBlockIdx = prevIdx;
        _cursorRunIdx = Math.Max(0, prevPara.Runs.Count - 1);
        _cursorOffset = joinOffset;
        MarkDirty();
    }

    private void DrawRuler()
    {
        RulerCanvas.Children.Clear();
        double widthPx = _document.Section.PageWidthPt * (96.0 / 72.0);
        RulerCanvas.Width = widthPx;
        double leftMargin = _document.Section.MarginLeftPt * (96.0 / 72.0);
        double rightMargin = widthPx - _document.Section.MarginRightPt * (96.0 / 72.0);

        RulerCanvas.Children.Add(new Rectangle { Width = Math.Max(0, leftMargin), Height = 22, Fill = new SolidColorBrush(Color.FromRgb(229, 231, 235)) });
        var rightShade = new Rectangle { Width = Math.Max(0, widthPx - rightMargin), Height = 22, Fill = new SolidColorBrush(Color.FromRgb(229, 231, 235)) };
        Canvas.SetLeft(rightShade, rightMargin);
        RulerCanvas.Children.Add(rightShade);

        const double cmPx = 96.0 / 2.54;
        for (double x = 0; x <= widthPx; x += cmPx / 2.0)
        {
            bool isCm = Math.Abs((x / cmPx) - Math.Round(x / cmPx)) < 0.05;
            var tick = new Line { X1 = x, X2 = x, Y1 = isCm ? 12 : 16, Y2 = 22, Stroke = Brushes.Gray, StrokeThickness = 0.8 };
            RulerCanvas.Children.Add(tick);
            if (isCm && x > 10)
            {
                var lbl = new TextBlock { Text = ((int)Math.Round(x / cmPx)).ToString(), FontSize = 9, Foreground = Brushes.DimGray };
                Canvas.SetLeft(lbl, x + 2);
                Canvas.SetTop(lbl, 2);
                RulerCanvas.Children.Add(lbl);
            }
        }
    }

    private void RefreshOutline()
    {
        var items = new List<OutlineItem>();
        for (int i = 0; i < _document.Blocks.Count; i++)
        {
            if (_document.Blocks[i] is WordParagraphModel p && p.HeadingLevel != HeadingLevelKind.None)
            {
                string prefix = p.HeadingLevel == HeadingLevelKind.Heading1 ? "■ " : "  • ";
                items.Add(new OutlineItem(prefix + p.FullText, i));
            }
        }

        OutlineListBox.ItemsSource = items;
    }

    private void OnOutlineSelected(object sender, SelectionChangedEventArgs e)
    {
        if (OutlineListBox.SelectedItem is OutlineItem item)
        {
            _cursorBlockIdx = item.BlockIndex;
            _cursorRunIdx = 0;
            _cursorOffset = 0;
            RefreshView();
        }
    }

    private void OnNewClick(object sender, RoutedEventArgs e) => NewDocument();
    private void OnOpenClick(object sender, RoutedEventArgs e) => ShowOpenDialog();
    private void OnSaveClick(object sender, RoutedEventArgs e) => Save();
    private void OnSaveAsClick(object sender, RoutedEventArgs e) => SaveAs();
    private void OnUndoClick(object sender, RoutedEventArgs e) { _undo.Undo(); MarkDirty(); }
    private void OnRedoClick(object sender, RoutedEventArgs e) { _undo.Redo(); MarkDirty(); }

    public void ShowOpenDialog()
    {
        if (!ConfirmClose()) return;
        var ofd = new OpenFileDialog
        {
            Filter = "対応文書すべて (*.docx;*.docm;*.dotx;*.doc;*.rtf;*.jtd;*.jtt;*.jfw;*.jsw;*.txt)|*.docx;*.docm;*.dotx;*.doc;*.rtf;*.jtd;*.jtt;*.jfw;*.jsw;*.txt|Word (*.docx;*.doc)|*.docx;*.doc|一太郎 (*.jtd;*.jfw)|*.jtd;*.jfw|すべて (*.*)|*.*"
        };
        if (ofd.ShowDialog() == true)
        {
            LoadFile(ofd.FileName);
        }
    }

    private void OnFontFamilyChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_isInitializing) return;

        if (FontFamilyCombo.SelectedItem is ComboBoxItem ci && ci.Content is string f)
        {
            var run = GetActiveRun(GetActiveParagraph());
            run.FontFamily = f;
            MarkDirty();
        }
    }

    private void OnFontSizeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_isInitializing) return;

        if (FontSizeCombo.SelectedItem is ComboBoxItem ci && double.TryParse(ci.Content?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double sz))
        {
            var run = GetActiveRun(GetActiveParagraph());
            run.FontSizePt = sz;
            MarkDirty();
        }
    }

    private void OnToggleBold(object sender, RoutedEventArgs e) { var r = GetActiveRun(GetActiveParagraph()); r.IsBold = !r.IsBold; MarkDirty(); }
    private void OnToggleItalic(object sender, RoutedEventArgs e) { var r = GetActiveRun(GetActiveParagraph()); r.IsItalic = !r.IsItalic; MarkDirty(); }
    private void OnToggleUnderline(object sender, RoutedEventArgs e)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.Underline = r.Underline == UnderlineKind.None ? UnderlineKind.Single : UnderlineKind.None;
        MarkDirty();
    }
    private void OnToggleStrike(object sender, RoutedEventArgs e) { var r = GetActiveRun(GetActiveParagraph()); r.IsStrikeThrough = !r.IsStrikeThrough; MarkDirty(); }

    private void OnTextColorSelected(object? sender, string hex)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.TextColorHex = string.IsNullOrEmpty(hex) ? "000000" : hex;
        MarkDirty();
    }

    private void OnHighlightColorSelected(object? sender, string hex)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.HighlightColorHex = hex;
        MarkDirty();
    }

    private void OnAlignLeft(object sender, RoutedEventArgs e) { GetActiveParagraph().Alignment = TextAlignmentKind.Left; MarkDirty(); }
    private void OnAlignCenter(object sender, RoutedEventArgs e) { GetActiveParagraph().Alignment = TextAlignmentKind.Center; MarkDirty(); }
    private void OnAlignRight(object sender, RoutedEventArgs e) { GetActiveParagraph().Alignment = TextAlignmentKind.Right; MarkDirty(); }
    private void OnAlignJustify(object sender, RoutedEventArgs e) { GetActiveParagraph().Alignment = TextAlignmentKind.Justify; MarkDirty(); }

    private void OnToggleBullet(object sender, RoutedEventArgs e)
    {
        var p = GetActiveParagraph();
        p.IsBullet = !p.IsBullet;
        p.ListMarkerText = p.IsBullet ? "• " : string.Empty;
        MarkDirty();
    }

    private void OnStyleNormal(object sender, RoutedEventArgs e)
    {
        var p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.None;
        foreach (var r in p.Runs) { r.FontSizePt = 11; r.IsBold = false; r.TextColorHex = "000000"; }
        MarkDirty();
    }

    private void OnStyleH1(object sender, RoutedEventArgs e)
    {
        var p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.Heading1;
        foreach (var r in p.Runs) { r.FontSizePt = 20; r.IsBold = true; r.TextColorHex = "185ABD"; }
        MarkDirty();
    }

    private void OnStyleH2(object sender, RoutedEventArgs e)
    {
        var p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.Heading2;
        foreach (var r in p.Runs) { r.FontSizePt = 15; r.IsBold = true; r.TextColorHex = "2B579A"; }
        MarkDirty();
    }

    private void OnInsertTableClick(object sender, RoutedEventArgs e)
    {
        var tbl = new WordTableModel { RowCount = 3, ColumnCount = 3 };
        for (int r = 0; r < 3; r++)
        {
            var row = new List<WordTableCellModel>();
            for (int c = 0; c < 3; c++)
            {
                row.Add(new WordTableCellModel
                {
                    Text = r == 0 ? $"見出し{c + 1}" : $"データ{r}-{c + 1}",
                    IsBold = r == 0,
                    BackgroundColorHex = r == 0 ? "E8EEF5" : "FFFFFF"
                });
            }

            tbl.Rows.Add(row);
        }

        _document.Tables.Add(tbl);
        int insIdx = Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count);
        _document.Blocks.Insert(insIdx, tbl);
        MarkDirty();
        StatusText.Text = "3×3の表を挿入しました。";
    }

    private void OnInsertImageClick(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog { Filter = "画像ファイル (*.png;*.jpg;*.bmp)|*.png;*.jpg;*.bmp" };
        if (ofd.ShowDialog() != true) return;
        byte[] bytes = File.ReadAllBytes(ofd.FileName);
        var img = new WordImageModel { ImageData = bytes, ContentType = "image/png", WidthEmu = 2200000L, HeightEmu = 1600000L };
        _document.Images.Add(img);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), img);
        MarkDirty();
    }

    private void OnInsertShapeClick(object sender, RoutedEventArgs e)
    {
        var shp = new WordShapeModel
        {
            ShapeType = ShapeTypeKind.RoundedRectangle,
            FillColorHex = "DBEAFE",
            OutlineColorHex = "185ABD",
            Text = "図形テキスト",
            WidthEmu = 2000000L,
            HeightEmu = 800000L
        };
        _document.Shapes.Add(shp);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), shp);
        MarkDirty();
    }

    private void OnInsertWordArtClick(object sender, RoutedEventArgs e)
    {
        var dlg = new WordArtDialog("KanoAyuOffice") { Owner = Window.GetWindow(this) };
        if (dlg.ShowDialog() != true) return;

        WordWordArtModel wa = dlg.ResultModel;
        _document.WordArts.Add(wa);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), wa);
        MarkDirty();
        StatusText.Text = $"ワードアート（{wa.Preset}）を挿入しました。";
    }

    private void OnHeaderFooterClick(object sender, RoutedEventArgs e)
    {
        string hdr = PromptSimple("ヘッダー設定", "ヘッダー文字列 ({Page}/{TotalPages} 利用可):", _document.Section.HeaderText);
        string ftr = PromptSimple("フッター設定", "フッター文字列 ({Page}/{TotalPages} 利用可):", _document.Section.FooterText);
        _document.Section.HeaderText = hdr;
        _document.Section.FooterText = ftr;
        MarkDirty();
    }

    private void OnInsertPageBreakClick(object sender, RoutedEventArgs e)
    {
        var pbPara = new WordParagraphModel();
        pbPara.Runs.Add(new WordRunModel { IsPageBreak = true });
        _document.Paragraphs.Add(pbPara);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), pbPara);
        MarkDirty();
    }

    private void OnPortraitClick(object sender, RoutedEventArgs e)
    {
        _document.Section.IsLandscape = false;
        _document.Section.PageWidthPt = 595.3;
        _document.Section.PageHeightPt = 841.9;
        MarkDirty();
    }

    private void OnLandscapeClick(object sender, RoutedEventArgs e)
    {
        _document.Section.IsLandscape = true;
        _document.Section.PageWidthPt = 841.9;
        _document.Section.PageHeightPt = 595.3;
        MarkDirty();
    }

    private void OnMarginsNarrowClick(object sender, RoutedEventArgs e) => SetMargins(36);
    private void OnMarginsNormalClick(object sender, RoutedEventArgs e) => SetMargins(72);
    private void OnMarginsWideClick(object sender, RoutedEventArgs e) => SetMargins(96);

    private void SetMargins(double pt)
    {
        _document.Section.MarginTopPt = pt;
        _document.Section.MarginBottomPt = pt;
        _document.Section.MarginLeftPt = pt;
        _document.Section.MarginRightPt = pt;
        MarkDirty();
    }

    private void OnViewPrintLayoutClick(object sender, RoutedEventArgs e) => SetViewMode(WordViewModeKind.PrintLayout);
    private void OnViewWebLayoutClick(object sender, RoutedEventArgs e) => SetViewMode(WordViewModeKind.WebLayout);
    private void OnViewReadModeClick(object sender, RoutedEventArgs e) => SetViewMode(WordViewModeKind.ReadMode);
    private void OnViewDraftClick(object sender, RoutedEventArgs e) => SetViewMode(WordViewModeKind.Draft);

    /// <summary>
    /// Switches the Word workspace view mode among Print Layout, Web Layout, Read Mode, and Draft.
    /// </summary>
    public void SetViewMode(WordViewModeKind mode)
    {
        _viewMode = mode;

        if (ViewPrintBtn != null) ViewPrintBtn.IsChecked = mode == WordViewModeKind.PrintLayout;
        if (ViewWebBtn != null) ViewWebBtn.IsChecked = mode == WordViewModeKind.WebLayout;
        if (ViewReadBtn != null) ViewReadBtn.IsChecked = mode == WordViewModeKind.ReadMode;
        if (ViewDraftBtn != null) ViewDraftBtn.IsChecked = mode == WordViewModeKind.Draft;

        bool allowRuler = mode is WordViewModeKind.PrintLayout or WordViewModeKind.Draft;
        if (RulerBar != null && RulerToggle != null)
        {
            RulerBar.Visibility = allowRuler && RulerToggle.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        if (DocScrollViewer != null)
        {
            DocScrollViewer.Background = mode switch
            {
                WordViewModeKind.WebLayout => Brushes.White,
                WordViewModeKind.ReadMode => new SolidColorBrush(Color.FromRgb(243, 239, 230)),
                _ => new SolidColorBrush(Color.FromRgb(233, 234, 237))
            };
        }

        RefreshView();
    }

    private void OnToggleRuler(object sender, RoutedEventArgs e)
    {
        if (_isInitializing || RulerBar == null || RulerToggle == null) return;
        bool allowRuler = _viewMode is WordViewModeKind.PrintLayout or WordViewModeKind.Draft;
        RulerBar.Visibility = allowRuler && RulerToggle.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
    }

    private void OnToggleOutline(object sender, RoutedEventArgs e)
    {
        if (_isInitializing || OutlinePane == null || OutlineToggle == null) return;
        OutlinePane.Visibility = OutlineToggle.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
    }

    private void OnZoomChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (_isInitializing || ZoomTransform == null || ZoomLabel == null) return;
        ZoomTransform.ScaleX = e.NewValue;
        ZoomTransform.ScaleY = e.NewValue;
        ZoomLabel.Text = $"{Math.Round(e.NewValue * 100)}%";
    }

    private void OnOpenFindReplace(object sender, RoutedEventArgs e) => OpenFindDialog();

    private void OpenFindDialog()
    {
        if (_findDialog == null || !_findDialog.IsLoaded)
        {
            _findDialog = new FindReplaceDialog { Owner = Window.GetWindow(this) };
            _findDialog.FindNextRequested += (_, req) =>
            {
                var sc = req.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
                for (int i = 0; i < _document.Blocks.Count; i++)
                {
                    int idx = (_cursorBlockIdx + 1 + i) % _document.Blocks.Count;
                    if (_document.Blocks[idx] is WordParagraphModel p && p.FullText.Contains(req.FindText, sc))
                    {
                        _cursorBlockIdx = idx;
                        _cursorRunIdx = 0;
                        _cursorOffset = 0;
                        RefreshView();
                        _findDialog.SetStatus($"段落 {idx + 1} で見つかりました。");
                        return;
                    }
                }

                _findDialog.SetStatus("見つかりませんでした。");
            };
            _findDialog.ReplaceRequested += (_, req) => ReplaceInDocument(req, single: true);
            _findDialog.ReplaceAllRequested += (_, req) => ReplaceInDocument(req, single: false);
            _findDialog.Show();
        }
        else
        {
            _findDialog.Activate();
        }
    }

    private void ReplaceInDocument(FindReplaceRequest req, bool single)
    {
        int count = 0;
        var sc = req.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        foreach (var p in _document.Paragraphs)
        {
            foreach (var r in p.Runs)
            {
                if (r.Text.Contains(req.FindText, sc))
                {
                    r.Text = r.Text.Replace(req.FindText, req.ReplaceText, sc);
                    count++;
                    if (single) break;
                }
            }

            if (single && count > 0) break;
        }

        if (count > 0) MarkDirty();
        _findDialog?.SetStatus($"{count} か所置換しました。");
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        var pd = new PrintDialog();
        if (pd.ShowDialog() != true) return;
        foreach (DocumentPageCanvas page in PagesHost.Children.OfType<DocumentPageCanvas>())
        {
            pd.PrintVisual(page, DocumentTitle);
        }
    }

    private void OnOpenVbaIdeClick(object sender, RoutedEventArgs e)
    {
        var ide = new VbaIdeWindow(_document.VbaModules, wordDoc: _document, onExecutedOrChanged: () => MarkDirty())
        {
            Owner = Window.GetWindow(this)
        };
        ide.ShowDialog();
    }

    private void OnRunFirstMacroClick(object sender, RoutedEventArgs e)
    {
        if (_document.VbaModules.Count == 0)
        {
            OnOpenVbaIdeClick(sender, e);
            return;
        }

        try
        {
            VbaEditorService.ExecuteWordMacro(_document.VbaModules, null, _document);
            MarkDirty();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"マクロエラー:\n{ex.Message}", "KanoAyu VBA", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    // Backstage handlers
    private void OnOpenBackstageClick(object sender, RoutedEventArgs e)
    {
        string prot = string.IsNullOrEmpty(_document.DocumentPassword)
            ? "保護状態: パスワードなし"
            : "保護状態: 🔒 パスワード保護中 (AES-256 Agile)";
        Backstage.RefreshRecentList(_currentFilePath, BuildWordStatsSummary(), prot);
        Backstage.Visibility = Visibility.Visible;
    }

    private void OnBackstageClose(object? s, EventArgs e) => Backstage.Visibility = Visibility.Collapsed;
    private void OnBackstageNew(object? s, EventArgs e) => NewDocument();
    private void OnBackstageOpen(object? s, EventArgs e) => ShowOpenDialog();
    private void OnBackstageOpenRecent(object? s, string path)
    {
        if (RecentFilesService.DetectDocumentKind(path) == DocumentKind.WordDocument)
        {
            if (ConfirmClose()) LoadFile(path);
        }
        else
        {
            RequestOpenFile?.Invoke(this, path);
        }
    }
    private void OnBackstageSave(object? s, EventArgs e) => Save();
    private void OnBackstageSaveAs(object? s, EventArgs e) => SaveAs();
    private void OnBackstagePrint(object? s, EventArgs e) => OnPrintClick(this, new RoutedEventArgs());
    private void OnBackstagePassword(object? s, EventArgs e) => OpenPasswordDialog();
    private void OnBackstageHistory(object? s, EventArgs e) => OpenHistoryDialog();
    private void OnBackstageExport(object? s, EventArgs e)
    {
        var sfd = new SaveFileDialog { Filter = "テキスト (*.txt)|*.txt|一太郎 (*.jtd)|*.jtd|RTF (*.rtf)|*.rtf", FileName = "export.txt" };
        if (sfd.ShowDialog() == true) WordDocumentIO.Save(_document, sfd.FileName);
    }

    private void MoveToAdjacentParagraph(int delta)
    {
        int next = _cursorBlockIdx + delta;
        while (next >= 0 && next < _document.Blocks.Count)
        {
            if (_document.Blocks[next] is WordParagraphModel pm)
            {
                _cursorBlockIdx = next;
                _cursorRunIdx = 0;
                _cursorOffset = Math.Min(_cursorOffset, pm.Runs.FirstOrDefault()?.Text.Length ?? 0);
                return;
            }

            next += delta;
        }
    }

    private void OnCopyClick(object sender, RoutedEventArgs e)
    {
        string text = GetActiveParagraph().FullText;
        if (!string.IsNullOrEmpty(text))
        {
            Clipboard.SetText(text);
            StatusText.Text = "現在の段落をクリップボードにコピーしました。";
        }
    }

    private void OnCutClick(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        if (string.IsNullOrEmpty(p.FullText)) return;

        Clipboard.SetText(p.FullText);
        p.Runs.Clear();
        p.Runs.Add(new WordRunModel { FontFamily = "Yu Gothic UI", FontSizePt = 11 });
        _cursorRunIdx = 0;
        _cursorOffset = 0;
        MarkDirty();
        StatusText.Text = "段落を切り取りました。";
    }

    private void OnPasteClick(object sender, RoutedEventArgs e)
    {
        if (!Clipboard.ContainsText()) return;
        string raw = Clipboard.GetText().Replace("\r\n", "\n");
        string[] lines = raw.Split('\n');

        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0)
            {
                WordParagraphModel p = GetActiveParagraph();
                SplitParagraphAtCursor(p, GetActiveRun(p));
            }

            InsertTextAtCursor(lines[i]);
        }
    }

    private void OnFontGrowClick(object sender, RoutedEventArgs e)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.FontSizePt = Math.Min(96, r.FontSizePt + 2);
        MarkDirty();
    }

    private void OnFontShrinkClick(object sender, RoutedEventArgs e)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.FontSizePt = Math.Max(6, r.FontSizePt - 2);
        MarkDirty();
    }

    private void OnClearFormatClick(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.None;
        p.IsBullet = false;
        p.ListMarkerText = string.Empty;
        p.ShadingColorHex = string.Empty;
        p.BottomBorderColorHex = string.Empty;
        p.IndentLeftPt = 0;

        foreach (WordRunModel r in p.Runs)
        {
            r.IsBold = false;
            r.IsItalic = false;
            r.Underline = UnderlineKind.None;
            r.IsStrikeThrough = false;
            r.VerticalScript = VerticalScriptKind.Normal;
            r.TextColorHex = "000000";
            r.HighlightColorHex = string.Empty;
            r.FontSizePt = 11;
        }

        MarkDirty();
    }

    private void OnToggleSuperscript(object sender, RoutedEventArgs e)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.VerticalScript = r.VerticalScript == VerticalScriptKind.Superscript ? VerticalScriptKind.Normal : VerticalScriptKind.Superscript;
        MarkDirty();
    }

    private void OnToggleSubscript(object sender, RoutedEventArgs e)
    {
        var r = GetActiveRun(GetActiveParagraph());
        r.VerticalScript = r.VerticalScript == VerticalScriptKind.Subscript ? VerticalScriptKind.Normal : VerticalScriptKind.Subscript;
        MarkDirty();
    }

    private void OnToggleNumberList(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        int num = 1;
        int prevIdx = _cursorBlockIdx - 1;
        if (prevIdx >= 0 && _document.Blocks[prevIdx] is WordParagraphModel prev && prev.IsBullet &&
            int.TryParse(prev.ListMarkerText.TrimEnd('.', ' '), out int prevNum))
        {
            num = prevNum + 1;
        }

        bool turningOn = !(p.IsBullet && p.ListMarkerText.Contains('.'));
        p.IsBullet = turningOn;
        p.ListMarkerText = turningOn ? $"{num}. " : string.Empty;
        MarkDirty();
    }

    private void OnIndentIncClick(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.IndentLeftPt = Math.Min(240, p.IndentLeftPt + 21);
        MarkDirty();
    }

    private void OnIndentDecClick(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.IndentLeftPt = Math.Max(0, p.IndentLeftPt - 21);
        MarkDirty();
    }

    private void OnLineSpacingChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_isInitializing || LineSpacingCombo?.SelectedItem is not ComboBoxItem ci) return;
        if (double.TryParse(ci.Tag?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double mult))
        {
            GetActiveParagraph().LineSpacingMultiplier = mult;
            MarkDirty();
        }
    }

    private void OnParaShadingSelected(object? sender, string hex)
    {
        GetActiveParagraph().ShadingColorHex = hex;
        MarkDirty();
    }

    private void OnToggleParaBorder(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.BottomBorderColorHex = string.IsNullOrEmpty(p.BottomBorderColorHex) ? "94A3B8" : string.Empty;
        MarkDirty();
    }

    private void OnStyleH3(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.Heading3;
        foreach (var r in p.Runs) { r.FontSizePt = 13; r.IsBold = true; r.TextColorHex = "1E40AF"; }
        MarkDirty();
    }

    private void OnStyleTitle(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.HeadingLevel = HeadingLevelKind.Heading1;
        p.Alignment = TextAlignmentKind.Center;
        p.BottomBorderColorHex = "185ABD";
        foreach (var r in p.Runs) { r.FontSizePt = 26; r.IsBold = true; r.TextColorHex = "0F172A"; }
        MarkDirty();
    }

    private void OnStyleQuote(object sender, RoutedEventArgs e)
    {
        WordParagraphModel p = GetActiveParagraph();
        p.IndentLeftPt = 24;
        p.ShadingColorHex = "F1F5F9";
        foreach (var r in p.Runs) { r.IsItalic = true; r.TextColorHex = "475569"; }
        MarkDirty();
    }

    private void OnInsertTextBoxClick(object sender, RoutedEventArgs e)
    {
        string txt = PromptSimple("テキストボックスの挿入", "ボックス内のテキスト:", "ポイント・補足メモ");
        var shp = new WordShapeModel
        {
            ShapeType = ShapeTypeKind.TextBox,
            FillColorHex = "FFFBEB",
            OutlineColorHex = "D97706",
            Text = txt,
            WidthEmu = 3200000L,
            HeightEmu = 850000L
        };
        _document.Shapes.Add(shp);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), shp);
        MarkDirty();
    }

    private void OnInsertHyperlinkClick(object sender, RoutedEventArgs e)
    {
        string url = PromptSimple("ハイパーリンクの挿入", "リンク先 URL (Ctrl+クリックで開きます):", "https://");
        if (string.IsNullOrWhiteSpace(url) || url == "https://") return;
        string label = PromptSimple("表示文字列", "リンクの表示テキスト:", url);

        WordParagraphModel p = GetActiveParagraph();
        var linkRun = new WordRunModel
        {
            Text = string.IsNullOrWhiteSpace(label) ? url : label,
            HyperlinkUrl = url.Trim(),
            TextColorHex = "0563C1",
            Underline = UnderlineKind.Single,
            FontFamily = "Yu Gothic UI",
            FontSizePt = 11
        };
        p.Runs.Add(linkRun);
        _cursorRunIdx = p.Runs.Count - 1;
        _cursorOffset = linkRun.Text.Length;
        MarkDirty();
    }

    private void OnInsertDateTimeClick(object sender, RoutedEventArgs e)
    {
        InsertTextAtCursor(DateTime.Now.ToString("yyyy年M月d日"));
    }

    private void OnOpenSymbolMenu(object sender, RoutedEventArgs e)
    {
        if (SymbolMenuBtn.ContextMenu == null) return;
        SymbolMenuBtn.ContextMenu.PlacementTarget = SymbolMenuBtn;
        SymbolMenuBtn.ContextMenu.IsOpen = true;
    }

    private void OnInsertSymbolItem(object sender, RoutedEventArgs e)
    {
        if (sender is MenuItem mi && mi.Tag is string sym)
        {
            InsertTextAtCursor(sym);
        }
    }

    private void OnInsertHorizontalRule(object sender, RoutedEventArgs e)
    {
        var hr = new WordParagraphModel { BottomBorderColorHex = "CBD5E1", SpacingAfterPt = 10 };
        hr.Runs.Add(new WordRunModel { Text = string.Empty });
        _document.Paragraphs.Add(hr);
        _document.Blocks.Insert(Math.Clamp(_cursorBlockIdx + 1, 0, _document.Blocks.Count), hr);
        MarkDirty();
    }

    private void OnApplyWordTheme(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string tag) return;
        var (hColor, font) = tag switch
        {
            "Mono" => ("111827", "Segoe UI"),
            "JapaneseRed" => ("991B1B", "Yu Mincho"),
            "Emerald" => ("065F46", "Meiryo"),
            _ => ("185ABD", "Yu Gothic UI")
        };

        foreach (WordParagraphModel p in _document.Paragraphs)
        {
            foreach (WordRunModel r in p.Runs)
            {
                r.FontFamily = font;
                if (p.HeadingLevel != HeadingLevelKind.None)
                {
                    r.TextColorHex = hColor;
                }
            }
        }

        MarkDirty();
        StatusText.Text = $"文書テーマ「{btn.Content}」を適用しました。";
    }

    private void OnOpenWatermarkMenu(object sender, RoutedEventArgs e)
    {
        if (WatermarkBtn.ContextMenu == null) return;
        WatermarkBtn.ContextMenu.PlacementTarget = WatermarkBtn;
        WatermarkBtn.ContextMenu.IsOpen = true;
    }

    private void OnSetWatermarkItem(object sender, RoutedEventArgs e)
    {
        if (sender is not MenuItem mi || mi.Tag is not string tag) return;
        if (tag == "__CUSTOM__")
        {
            tag = PromptSimple("カスタム透かし", "背景に表示する透かし文字:", "取扱注意");
        }

        _document.Section.WatermarkText = tag;
        MarkDirty();
    }

    private void OnPageBgColorSelected(object? sender, string hex)
    {
        _document.Section.PageBackgroundHex = string.IsNullOrWhiteSpace(hex) ? "FFFFFF" : hex;
        MarkDirty();
    }

    private void OnTogglePageBorder(object sender, RoutedEventArgs e)
    {
        _document.Section.HasPageBorder = PageBorderToggle?.IsChecked == true;
        MarkDirty();
    }

    private void OnTextHorizontalClick(object sender, RoutedEventArgs e)
    {
        _document.Section.IsVerticalText = false;
        SyncLayoutToggles();
        MarkDirty();
        StatusText.Text = "横書きレイアウトに切り替えました。";
    }

    private void OnTextVerticalClick(object sender, RoutedEventArgs e)
    {
        _document.Section.IsVerticalText = true;
        SyncLayoutToggles();
        MarkDirty();
        StatusText.Text = "日本語 縦書きレイアウト (右から左) に切り替えました。";
    }

    private void OnGridModeTagClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string tag) return;
        if (!Enum.TryParse<WordGridModeKind>(tag, out var gm)) return;

        _document.Section.GridMode = gm;
        if (gm is WordGridModeKind.Genko20x20 or WordGridModeKind.Genko20x10 && !_document.Section.IsLandscape)
        {
            _document.Section.IsLandscape = true;
            _document.Section.PageWidthPt = 841.9;
            _document.Section.PageHeightPt = 595.3;
        }

        SetViewMode(WordViewModeKind.PrintLayout);
        MarkDirty();
        StatusText.Text = $"用紙モード「{btn.Content}」を適用しました。";
    }

    private void OnQuickSquaredModeClick(object sender, RoutedEventArgs e)
    {
        _document.Section.GridMode = WordGridModeKind.Squared5mm;
        _document.Section.MarginTopPt = 36;
        _document.Section.MarginBottomPt = 36;
        _document.Section.MarginLeftPt = 36;
        _document.Section.MarginRightPt = 36;
        SetViewMode(WordViewModeKind.PrintLayout);
        MarkDirty();
        StatusText.Text = "方眼紙モード (5mm方眼・狭余白) に切り替えました。";
    }

    private void OnQuickGenkoModeClick(object sender, RoutedEventArgs e)
    {
        _document.Section.IsVerticalText = true;
        _document.Section.GridMode = WordGridModeKind.Genko20x20;
        _document.Section.IsLandscape = true;
        _document.Section.PageWidthPt = 841.9;
        _document.Section.PageHeightPt = 595.3;
        _document.Section.MarginTopPt = 42;
        _document.Section.MarginBottomPt = 42;
        _document.Section.MarginLeftPt = 42;
        _document.Section.MarginRightPt = 42;
        SyncLayoutToggles();
        SetViewMode(WordViewModeKind.PrintLayout);
        MarkDirty();
        StatusText.Text = "縦書き原稿用紙モード (400字詰 20×20) に切り替えました。";
    }

    private void OnResetStandardPaperClick(object sender, RoutedEventArgs e)
    {
        _document.Section.GridMode = WordGridModeKind.None;
        _document.Section.IsVerticalText = false;
        _document.Section.IsLandscape = false;
        _document.Section.PageWidthPt = 595.3;
        _document.Section.PageHeightPt = 841.9;
        SetMargins(72);
        SyncLayoutToggles();
        MarkDirty();
        StatusText.Text = "標準用紙 (A4 横書き) に戻しました。";
    }

    private void OnPaperSizeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_isInitializing || PaperSizeCombo?.SelectedItem is not ComboBoxItem ci || ci.Tag is not string tag) return;
        var (w, h) = tag switch
        {
            "B5" => (515.9, 728.5),
            "A3" => (841.9, 1190.6),
            "Letter" => (612.0, 792.0),
            _ => (595.3, 841.9)
        };

        _document.Section.PageWidthPt = _document.Section.IsLandscape ? h : w;
        _document.Section.PageHeightPt = _document.Section.IsLandscape ? w : h;
        MarkDirty();
    }

    private void OnColumnsTagClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || !int.TryParse(btn.Tag?.ToString(), out int cols)) return;

        _document.Section.ColumnCount = Math.Clamp(cols, 1, 3);
        if (cols > 1) _document.Section.IsVerticalText = false;
        SyncLayoutToggles();
        MarkDirty();
        StatusText.Text = $"{cols} 段組みに設定しました。";
    }

    private void OnZoomResetClick(object sender, RoutedEventArgs e)
    {
        if (ZoomSlider != null) ZoomSlider.Value = 1.0;
    }

    private void OnPasswordProtectClick(object sender, RoutedEventArgs e) => OpenPasswordDialog();

    private void OpenPasswordDialog()
    {
        var dlg = new PasswordDialog(PasswordDialogMode.ConfigureProtection, DocumentTitle, _document.DocumentPassword);
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() != true) return;

        if (dlg.Outcome == PasswordDialogOutcome.Cleared)
        {
            _document.DocumentPassword = string.Empty;
            MarkDirty();
            StatusText.Text = "パスワード保護を解除しました（次回保存時に反映されます）。";
            return;
        }

        if (dlg.Outcome == PasswordDialogOutcome.Applied)
        {
            _document.DocumentPassword = dlg.EnteredPassword;
            MarkDirty();
            StatusText.Text = "🔒 パスワード保護を設定しました（保存時に AES-256 Agile 暗号化されます）。";
        }
    }

    private void OnVersionHistoryClick(object sender, RoutedEventArgs e) => OpenHistoryDialog();

    private void OpenHistoryDialog()
    {
        string lines = string.Join("\n", _document.Paragraphs.Select(p => p.FullText));
        var dlg = new VersionHistoryDialog(
            _currentFilePath,
            DocumentKind.WordDocument,
            BuildWordStatsSummary(),
            lines,
            _document.DocumentPassword,
            () => Save());
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() == true && dlg.RestoredVersion && !string.IsNullOrEmpty(_currentFilePath))
        {
            LoadFile(_currentFilePath);
            StatusText.Text = "選択したバージョンに復元しました。";
        }
    }

    private static void TryLaunchUrl(string url)
    {
        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch
        {
        }
    }

    private string PromptSimple(string title, string label, string defaultVal)
    {
        var win = new Window
        {
            Title = title,
            Width = 380,
            Height = 155,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = Window.GetWindow(this),
            ResizeMode = ResizeMode.NoResize
        };
        var sp = new StackPanel { Margin = new Thickness(14) };
        sp.Children.Add(new TextBlock { Text = label, Margin = new Thickness(0, 0, 0, 8) });
        var tb = new TextBox { Text = defaultVal, Height = 26, Margin = new Thickness(0, 0, 0, 10) };
        sp.Children.Add(tb);
        var ok = new Button { Content = "OK", Width = 80, IsDefault = true, HorizontalAlignment = HorizontalAlignment.Right };
        ok.Click += (_, _) => win.DialogResult = true;
        sp.Children.Add(ok);
        win.Content = sp;
        return win.ShowDialog() == true ? tb.Text : defaultVal;
    }

    private void OnWpQuickCopyClick(object sender, RoutedEventArgs e)
    {
        WordPressPane.CopyQuick(entireDocument: true);
        StatusText.Text = "WordPress用HTMLをクリップボードにコピーしました";
    }

    private void OnWpPaneToggleClick(object sender, RoutedEventArgs e)
    {
        bool show = WordPressPane.Visibility != Visibility.Visible;
        CloseAllRightPanes();
        if (!show) return;

        WordPressPane.Visibility = Visibility.Visible;
        WordPressPane.RefreshPreview();
    }

    private void OnCloseRightPane(object? sender, EventArgs e) => CloseAllRightPanes();

    private void CloseAllRightPanes()
    {
        WordPressPane.Visibility = Visibility.Collapsed;
        ProofreadPane.Visibility = Visibility.Collapsed;
        AddinHostPane.Visibility = Visibility.Collapsed;
    }

    private void OnProofreadToggleClick(object sender, RoutedEventArgs e) => ToggleProofreadPane();

    private void ToggleProofreadPane()
    {
        bool show = ProofreadPane.Visibility != Visibility.Visible;
        CloseAllRightPanes();
        if (!show) return;

        ProofreadPane.Visibility = Visibility.Visible;
        ProofreadPane.RefreshAnalysis();
    }

    private void OnProofreadFixAllClick(object sender, RoutedEventArgs e)
    {
        int fixedCount = ProofreadPane.ApplyAllAutoFixes();
        StatusText.Text = fixedCount > 0
            ? $"文章校正: {fixedCount} か所を自動修正しました"
            : "文章校正: 自動修正が必要な箇所はありませんでした";

        if (ProofreadPane.Visibility != Visibility.Visible)
        {
            CloseAllRightPanes();
            ProofreadPane.Visibility = Visibility.Visible;
            ProofreadPane.RefreshAnalysis();
        }
    }

    private void OnWordCountClick(object sender, RoutedEventArgs e)
    {
        ProofreadReportModel rpt = ProofreadingService.Analyze(_document);
        MessageBox.Show(
            $"文字数（空白含む）: {rpt.TotalChars:N0} 文字\n" +
            $"文字数（空白除く）: {rpt.NonSpaceChars:N0} 文字\n" +
            $"段落数: {rpt.ParagraphCount:N0} 段落\n" +
            $"文数: {rpt.SentenceCount:N0} 文\n" +
            $"文体傾向: {rpt.DominantStyleLabel}\n" +
            $"読了時間の目安: 約 {rpt.ReadMinutes:0.0} 分\n" +
            $"校正検出数: 誤り {rpt.ErrorCount} / 注意 {rpt.WarningCount} / 提案 {rpt.SuggestionCount}",
            "文字カウント・文章統計",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void NavigateToBlock(int blockIdx, int charOffset)
    {
        if (blockIdx < 0 || blockIdx >= _document.Blocks.Count) return;

        _cursorBlockIdx = blockIdx;
        _cursorRunIdx = 0;
        _cursorOffset = 0;

        if (_document.Blocks[blockIdx] is WordParagraphModel para && para.Runs.Count > 0)
        {
            int pos = 0;
            for (int i = 0; i < para.Runs.Count; i++)
            {
                WordRunModel r = para.Runs[i];
                int len = r.IsTab || r.IsLineBreak ? 1 : r.Text.Length;
                if (charOffset <= pos + len || i == para.Runs.Count - 1)
                {
                    _cursorRunIdx = i;
                    _cursorOffset = Math.Clamp(charOffset - pos, 0, r.Text.Length);
                    break;
                }

                pos += len;
            }
        }

        RefreshView();
        ImeInputBox.Focus();
    }

    private async void OnAddinManagerClick(object sender, RoutedEventArgs e)
    {
        await AddinRibbonHelper.OpenManagerAsync(
            this,
            OfficeHostKind.Word,
            RefreshAddinRibbon,
            entry => LaunchWordAddin(entry, null));
    }

    private void RefreshAddinRibbon()
    {
        AddinRibbonHelper.PopulateButtons(
            AddinButtonsPanel,
            OfficeHostKind.Word,
            TryFindResource("RibbonButtonStyle") as Style,
            (entry, cmd) => _ = LaunchWordAddin(entry, cmd));
    }

    private async Task LaunchWordAddin(OfficeAddinEntry entry, OfficeAddinCommandModel? cmd)
    {
        if (entry.Kind == OfficeAddinKind.WebManifest)
        {
            CloseAllRightPanes();
            AddinHostPane.Visibility = Visibility.Visible;
            await AddinHostPane.LoadAddinAsync(entry, cmd);
            return;
        }

        if (AddinRibbonHelper.TryRunVbaAddin(entry, mods => VbaEditorService.ExecuteWordMacro(mods, null, _document)))
        {
            MarkDirty();
        }
    }
}
