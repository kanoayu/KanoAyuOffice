using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using KanoAyuOffice.UI.Controls;
using Microsoft.Win32;
using Path = System.IO.Path;

namespace KanoAyuOffice.UI.Workspaces;

public partial class ExcelWorkspaceControl : UserControl, IDocumentWorkspace
{
    private SpreadsheetWorkbookModel _workbook = new();
    private string _currentFilePath = string.Empty;
    private bool _isModified;
    private bool _suppressUiSync = true;
    private FindReplaceDialog? _findDialog;
    private readonly Stack<Dictionary<string, (string Val, string Formula, string Fmt)>> _undoStack = new();
    private readonly Stack<Dictionary<string, (string Val, string Formula, string Fmt)>> _redoStack = new();

    public DocumentKind Kind => DocumentKind.ExcelWorkbook;
    public string DocumentTitle => string.IsNullOrEmpty(_currentFilePath) ? "Book1.xlsx" : Path.GetFileName(_currentFilePath);
    public string CurrentFilePath => _currentFilePath;
    public bool IsModified => _isModified;
    public ExcelViewModeKind ViewMode => GridControl.ViewMode;

    public event EventHandler? StateChanged;
    public event EventHandler<string>? RequestOpenFile;

    public ExcelWorkspaceControl()
    {
        InitializeComponent();
        FontFamilyCombo.SelectedIndex = 0;
        FontSizeCombo.SelectedIndex = 2;

        GridControl.SelectionChanged += (_, _) => UpdateSelectionUi();
        GridControl.CellCommitted += (_, _) =>
        {
            _isModified = true;
            NotifyStateChanged();
        };

        BindWorkbook();
        AddinHostPane.AttachBridge(new ExcelAddinBridge(
            () => _workbook,
            () => (GridControl.SelMinRow, GridControl.SelMinCol, GridControl.SelMaxRow, GridControl.SelMaxCol),
            () => Dispatcher.Invoke(() =>
            {
                FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
                _isModified = true;
                GridControl.RefreshView();
                UpdateSelectionUi();
                NotifyStateChanged();
            })));
        RefreshAddinRibbon();
        _isModified = false;
        _suppressUiSync = false;
    }

    private void BindWorkbook()
    {
        _suppressUiSync = true;
        try
        {
            var sheet = _workbook.ActiveSheet;
            GridLinesToggle.IsChecked = sheet.ShowGridLines;
            GridControl.Bind(_workbook, sheet);

            if (sheet.ZoomScalePercent is >= 50 and <= 200)
            {
                double zoom = sheet.ZoomScalePercent / 100.0;
                GridControl.ZoomScale = zoom;
                ZoomSlider.Value = zoom;
                ZoomLabel.Text = $"{sheet.ZoomScalePercent}%";
            }

            ExcelViewModeKind mode = sheet.SheetViewMode.ToLowerInvariant() switch
            {
                "pagebreakpreview" => ExcelViewModeKind.PageBreakPreview,
                "pagelayout" => ExcelViewModeKind.PageLayout,
                _ => ExcelViewModeKind.Normal
            };
            SetViewMode(mode);

            RebuildSheetTabs();
            UpdateSelectionUi();
        }
        finally
        {
            _suppressUiSync = false;
        }
    }

    public void NewDocument()
    {
        if (!ConfirmClose()) return;
        _workbook = new SpreadsheetWorkbookModel();
        _currentFilePath = string.Empty;
        _isModified = false;
        BindWorkbook();
        NotifyStateChanged();
        StatusText.Text = "新規ブックを作成しました。";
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
                _workbook = WorkbookIO.Load(filePath, password);
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                _currentFilePath = ext is ".xltx" ? string.Empty : filePath;
                _isModified = false;
                _undoStack.Clear();
                _redoStack.Clear();
                RecentFilesService.AddRecent(filePath, DocumentKind.ExcelWorkbook);
                BindWorkbook();
                NotifyStateChanged();
                string lockTag = string.IsNullOrEmpty(_workbook.DocumentPassword) ? string.Empty : " 🔒";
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
                MessageBox.Show($"ブック読み込みエラー:\n{ex.Message}", "KanoAyu Excel", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
        }
    }

    public bool Save()
    {
        if (string.IsNullOrEmpty(_currentFilePath)) return SaveAs();
        string ext = Path.GetExtension(_currentFilePath).ToLowerInvariant();
        if (ext is ".wk3" or ".wk4" or ".123" or ".wks") return SaveAs();
        return SaveToPath(_currentFilePath);
    }

    public bool SaveAs()
    {
        var sfd = new SaveFileDialog
        {
            Filter = "Excel ブック (*.xlsx)|*.xlsx|マクロ有効ブック (*.xlsm)|*.xlsm|Excel 97-2003 (*.xls)|*.xls|Excel テンプレート (*.xltx)|*.xltx|Lotus 1-2-3 (*.wk1)|*.wk1|CSV UTF-8 (*.csv)|*.csv|タブ区切り (*.tsv)|*.tsv",
            DefaultExt = ".xlsx",
            FileName = string.IsNullOrEmpty(_currentFilePath) ? "Book1.xlsx" : Path.GetFileName(_currentFilePath)
        };
        if (sfd.ShowDialog() != true) return false;
        return SaveToPath(sfd.FileName);
    }

    private bool SaveToPath(string path)
    {
        try
        {
            WorkbookIO.Save(_workbook, path);
            _currentFilePath = path;
            _isModified = false;
            RecentFilesService.AddRecent(path, DocumentKind.ExcelWorkbook);
            DocumentHistoryService.RecordVersion(
                path,
                DocumentKind.ExcelWorkbook,
                BuildBookStatsSummary(),
                "上書き保存",
                HistorySnapshotKind.AutoOnSave);
            NotifyStateChanged();
            string lockTag = string.IsNullOrEmpty(_workbook.DocumentPassword) ? string.Empty : " 🔒暗号化済";
            StatusText.Text = $"保存しました: {Path.GetFileName(path)}{lockTag} ({DateTime.Now:HH:mm:ss})";
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"保存エラー:\n{ex.Message}", "KanoAyu Excel", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
    }

    private string BuildBookStatsSummary()
    {
        return $"シート数 {_workbook.Worksheets.Count} / セル {_workbook.ActiveSheet.Cells.Count}";
    }

    private void PushUndoSnapshot()
    {
        var snap = new Dictionary<string, (string, string, string)>();
        foreach (var kv in _workbook.ActiveSheet.Cells)
        {
            snap[kv.Key] = (kv.Value.Value, kv.Value.Formula, kv.Value.NumberFormat);
        }

        _undoStack.Push(snap);
        _redoStack.Clear();
    }

    private void RestoreSheetSnapshot(Dictionary<string, (string Val, string Formula, string Fmt)> snap)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        foreach (SpreadsheetCellModel c in ws.Cells.Values)
        {
            c.Value = string.Empty;
            c.Formula = string.Empty;
        }

        foreach (var kv in snap)
        {
            string[] rc = kv.Key.Split(':');
            if (rc.Length == 2 && int.TryParse(rc[0], out int r) && int.TryParse(rc[1], out int col))
            {
                var cell = ws.GetCell(r, col);
                cell.Value = kv.Value.Val;
                cell.Formula = kv.Value.Formula;
                cell.NumberFormat = kv.Value.Fmt;
            }
        }

        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        UpdateSelectionUi();
        NotifyStateChanged();
    }

    public bool ConfirmClose()
    {
        if (!_isModified) return true;
        var res = MessageBox.Show($"'{DocumentTitle}' の変更を保存しますか？", "KanoAyu Excel", MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
        if (res == MessageBoxResult.Yes) return Save();
        return res == MessageBoxResult.No;
    }

    private void NotifyStateChanged() => StateChanged?.Invoke(this, EventArgs.Empty);

    private void UpdateSelectionUi()
    {
        _suppressUiSync = true;
        try
        {
            string addr = FormulaEvaluator.ToCellReference(GridControl.ActiveRow, GridControl.ActiveCol);
            NameBox.Text = addr;
            var cell = _workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol);
            FormulaBarBox.Text = cell == null ? string.Empty : (!string.IsNullOrEmpty(cell.Formula) ? cell.Formula : cell.Value);

            var nums = new List<double>();
            int nonEmptyCount = 0;
            for (int r = GridControl.SelMinRow; r <= Math.Min(GridControl.SelMaxRow, GridControl.SelMinRow + 200); r++)
            {
                for (int c = GridControl.SelMinCol; c <= Math.Min(GridControl.SelMaxCol, GridControl.SelMinCol + 40); c++)
                {
                    var sc = _workbook.ActiveSheet.TryGetCell(r, c);
                    if (sc == null || string.IsNullOrEmpty(sc.Value)) continue;
                    nonEmptyCount++;
                    if (double.TryParse(sc.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double nv))
                    {
                        nums.Add(nv);
                    }
                }
            }

            if (nums.Count >= 2)
            {
                SelectionSummaryText.Text = $"平均: {nums.Average():G6}   データの個数: {nonEmptyCount}   合計: {nums.Sum():G12}";
            }
            else if (!string.IsNullOrEmpty(cell?.Comment))
            {
                SelectionSummaryText.Text = $"コメント: {cell.Comment}";
            }
            else
            {
                SelectionSummaryText.Text = string.Empty;
            }
        }
        finally
        {
            _suppressUiSync = false;
        }
    }

    private void RebuildSheetTabs()
    {
        SheetTabsPanel.Children.Clear();
        for (int i = 0; i < _workbook.Worksheets.Count; i++)
        {
            int idx = i;
            var ws = _workbook.Worksheets[i];
            bool active = idx == _workbook.ActiveSheetIndex;

            var btn = new Button
            {
                Content = ws.Name,
                Padding = new Thickness(12, 3, 12, 3),
                Margin = new Thickness(0, 0, 3, 0),
                Background = active ? Brushes.White : new SolidColorBrush(Color.FromRgb(229, 231, 235)),
                Foreground = active ? new SolidColorBrush(Color.FromRgb(16, 124, 65)) : new SolidColorBrush(Color.FromRgb(55, 65, 81)),
                FontWeight = active ? FontWeights.Bold : FontWeights.Normal,
                BorderBrush = new SolidColorBrush(Color.FromRgb(209, 213, 219)),
                BorderThickness = new Thickness(1, 1, 1, active ? 2 : 1),
                Cursor = Cursors.Hand
            };

            if (!string.IsNullOrEmpty(ws.TabColorHex))
            {
                try { btn.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#" + ws.TabColorHex.TrimStart('#'))); } catch { }
            }

            btn.Click += (_, _) => SwitchSheet(idx);
            btn.MouseDoubleClick += (_, _) => RenameSheet(idx);

            var cm = new ContextMenu();
            var mRename = new MenuItem { Header = "シート名の変更" };
            mRename.Click += (_, _) => RenameSheet(idx);
            var mDup = new MenuItem { Header = "シートの複製" };
            mDup.Click += (_, _) => DuplicateSheet(idx);
            var mDel = new MenuItem { Header = "シートの削除" };
            mDel.Click += (_, _) => DeleteSheet(idx);
            cm.Items.Add(mRename);
            cm.Items.Add(mDup);
            cm.Items.Add(mDel);
            btn.ContextMenu = cm;

            SheetTabsPanel.Children.Add(btn);
        }
    }

    private void SwitchSheet(int idx)
    {
        if (idx < 0 || idx >= _workbook.Worksheets.Count) return;
        _workbook.ActiveSheetIndex = idx;
        BindWorkbook();
    }

    private void RenameSheet(int idx)
    {
        var ws = _workbook.Worksheets[idx];
        string name = PromptSimple("シート名の変更", "新しいシート名:", ws.Name);
        if (!string.IsNullOrWhiteSpace(name))
        {
            ws.Name = name.Trim();
            _isModified = true;
            RebuildSheetTabs();
            NotifyStateChanged();
        }
    }

    private void DuplicateSheet(int idx)
    {
        var src = _workbook.Worksheets[idx];
        var copy = new SpreadsheetWorksheetModel { Name = src.Name + " (2)", MaxRow = src.MaxRow, MaxColumn = src.MaxColumn };
        foreach (var c in src.Cells.Values)
        {
            copy.SetCellValue(c.Row, c.Column, c.Value, c.Formula);
            copy.GetCell(c.Row, c.Column).NumberFormat = c.NumberFormat;
        }
        _workbook.Worksheets.Add(copy);
        _workbook.ActiveSheetIndex = _workbook.Worksheets.Count - 1;
        _isModified = true;
        BindWorkbook();
        NotifyStateChanged();
    }

    private void DeleteSheet(int idx)
    {
        if (_workbook.Worksheets.Count <= 1) return;
        _workbook.Worksheets.RemoveAt(idx);
        _workbook.ActiveSheetIndex = Math.Clamp(_workbook.ActiveSheetIndex, 0, _workbook.Worksheets.Count - 1);
        _isModified = true;
        BindWorkbook();
        NotifyStateChanged();
    }

    private void OnAddSheetClick(object sender, RoutedEventArgs e)
    {
        int n = _workbook.Worksheets.Count + 1;
        while (_workbook.Worksheets.Any(w => w.Name.Equals($"Sheet{n}", StringComparison.OrdinalIgnoreCase))) n++;
        _workbook.Worksheets.Add(new SpreadsheetWorksheetModel { Name = $"Sheet{n}" });
        _workbook.ActiveSheetIndex = _workbook.Worksheets.Count - 1;
        _isModified = true;
        BindWorkbook();
        NotifyStateChanged();
    }

    private void ApplyToSelection(Action<SpreadsheetCellModel> editAction)
    {
        var ws = _workbook.ActiveSheet;
        for (int r = GridControl.SelMinRow; r <= GridControl.SelMaxRow; r++)
        {
            for (int c = GridControl.SelMinCol; c <= GridControl.SelMaxCol; c++)
            {
                editAction(ws.GetCell(r, c));
            }
        }

        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnWorkspacePreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.F11 && (Keyboard.Modifiers & ModifierKeys.Alt) != 0)
        {
            OnOpenVbaIdeClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.F9)
        {
            OnRecalcClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.F && (Keyboard.Modifiers & ModifierKeys.Control) != 0)
        {
            OnOpenFindReplace(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.Z && (Keyboard.Modifiers & ModifierKeys.Control) != 0)
        {
            OnUndoClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.Y && (Keyboard.Modifiers & ModifierKeys.Control) != 0)
        {
            OnRedoClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.C && (Keyboard.Modifiers & ModifierKeys.Control) != 0 && Keyboard.FocusedElement is not TextBox)
        {
            OnCopyClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.X && (Keyboard.Modifiers & ModifierKeys.Control) != 0 && Keyboard.FocusedElement is not TextBox)
        {
            OnCutClick(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.V && (Keyboard.Modifiers & ModifierKeys.Control) != 0 && Keyboard.FocusedElement is not TextBox)
        {
            OnPasteClick(sender, e);
            e.Handled = true;
        }
    }

    private void OnNameBoxKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            var (r, c) = FormulaEvaluator.ParseCellReference(NameBox.Text);
            GridControl.NavigateTo(r, c);
            GridControl.Focus();
            e.Handled = true;
        }
    }

    private void OnFormulaBarKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            GridControl.ApplyCellInput(GridControl.ActiveRow, GridControl.ActiveCol, FormulaBarBox.Text);
            GridControl.Focus();
            e.Handled = true;
        }
    }

    private void OnNewClick(object sender, RoutedEventArgs e) => NewDocument();
    private void OnOpenClick(object sender, RoutedEventArgs e) => ShowOpenDialog();
    private void OnSaveClick(object sender, RoutedEventArgs e) => Save();

    public void ShowOpenDialog()
    {
        if (!ConfirmClose()) return;
        var ofd = new OpenFileDialog
        {
            Filter = "対応スプレッドシート (*.xlsx;*.xlsm;*.xltx;*.xls;*.wk1;*.wk3;*.wk4;*.123;*.wks;*.csv;*.tsv)|*.xlsx;*.xlsm;*.xltx;*.xls;*.wk1;*.wk3;*.wk4;*.123;*.wks;*.csv;*.tsv|Excel (*.xlsx;*.xls)|*.xlsx;*.xls|Lotus 1-2-3 (*.wk1;*.wk3;*.123)|*.wk1;*.wk3;*.123|すべて (*.*)|*.*"
        };
        if (ofd.ShowDialog() == true)
        {
            LoadFile(ofd.FileName);
        }
    }

    private void OnFontFamilyChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressUiSync) return;
        if (FontFamilyCombo.SelectedItem is ComboBoxItem ci && ci.Content is string f)
        {
            ApplyToSelection(c => c.FontFamily = f);
        }
    }

    private void OnFontSizeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressUiSync) return;
        if (FontSizeCombo.SelectedItem is ComboBoxItem ci && double.TryParse(ci.Content?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double sz))
        {
            ApplyToSelection(c => c.FontSizePt = sz);
        }
    }

    private void OnToggleBold(object sender, RoutedEventArgs e)
    {
        bool target = !(_workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol)?.IsBold ?? false);
        ApplyToSelection(c => c.IsBold = target);
    }

    private void OnToggleItalic(object sender, RoutedEventArgs e)
    {
        bool target = !(_workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol)?.IsItalic ?? false);
        ApplyToSelection(c => c.IsItalic = target);
    }

    private void OnToggleUnderline(object sender, RoutedEventArgs e)
    {
        bool target = !(_workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol)?.IsUnderline ?? false);
        ApplyToSelection(c => c.IsUnderline = target);
    }

    private void OnBorderGridClick(object sender, RoutedEventArgs e)
    {
        ApplyToSelection(c =>
        {
            var side = new CellBorderSideModel { Style = CellBorderStyleKind.Thin, ColorHex = "000000" };
            c.Borders = new CellBordersModel { Left = side, Right = side.Clone(), Top = side.Clone(), Bottom = side.Clone() };
        });
    }

    private void OnBorderClearClick(object sender, RoutedEventArgs e)
    {
        ApplyToSelection(c => { c.Borders = new CellBordersModel(); c.BorderStyle = string.Empty; });
    }

    private void OnFillColorSelected(object? s, string hex) => ApplyToSelection(c => c.BackgroundColorHex = hex);
    private void OnTextColorSelected(object? s, string hex) => ApplyToSelection(c => c.TextColorHex = hex);
    private void OnAlignLeft(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.Alignment = TextAlignmentKind.Left);
    private void OnAlignCenter(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.Alignment = TextAlignmentKind.Center);
    private void OnAlignRight(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.Alignment = TextAlignmentKind.Right);
    private void OnToggleWrapText(object sender, RoutedEventArgs e)
    {
        bool target = !(_workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol)?.WrapText ?? false);
        ApplyToSelection(c => c.WrapText = target);
    }

    private void OnMergeCellsClick(object sender, RoutedEventArgs e)
    {
        int r1 = GridControl.SelMinRow, r2 = GridControl.SelMaxRow;
        int c1 = GridControl.SelMinCol, c2 = GridControl.SelMaxCol;
        if (r1 == r2 && c1 == c2) return;

        var ws = _workbook.ActiveSheet;
        string refStr = $"{FormulaEvaluator.ToCellReference(r1, c1)}:{FormulaEvaluator.ToCellReference(r2, c2)}";
        if (!ws.MergedRanges.Contains(refStr)) ws.MergedRanges.Add(refStr);

        var origin = ws.GetCell(r1, c1);
        origin.IsMergedOrigin = true;
        origin.MergeAcross = c2 - c1;
        origin.MergeDown = r2 - r1;

        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                if (r == r1 && c == c1) continue;
                ws.GetCell(r, c).IsMergedChild = true;
            }
        }

        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnUnmergeCellsClick(object sender, RoutedEventArgs e)
    {
        ApplyToSelection(c => { c.IsMergedOrigin = false; c.IsMergedChild = false; c.MergeAcross = 0; c.MergeDown = 0; });
    }

    private void OnNumFmtChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressUiSync || GridControl == null || NumFmtCombo == null) return;
        if (NumFmtCombo.SelectedItem is ComboBoxItem ci && ci.Tag is string fmt)
        {
            ApplyToSelection(c => c.NumberFormat = fmt);
        }
    }

    private void OnInsertColumnChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Column);
    private void OnInsertLineChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Line);
    private void OnInsertPieChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Pie);

    private void AddChart(OfficeChartKind kind)
    {
        var ws = _workbook.ActiveSheet;
        int r1 = GridControl.SelMinRow;
        int r2 = GridControl.SelMaxRow > r1 ? GridControl.SelMaxRow : Math.Max(r1 + 1, Math.Min(ws.MaxRow, 6));
        int catCol = GridControl.SelMinCol;
        int valCol = GridControl.SelMaxCol > catCol ? GridControl.SelMinCol + 1 : catCol + 1;

        ws.Charts.Add(new SpreadsheetChartModel
        {
            Title = $"{ws.Name} グラフ",
            ChartKind = kind,
            CategoryColumn = catCol,
            ValueColumn = valCol,
            StartRow = r1,
            EndRow = r2,
            PositionColumn = valCol + 2,
            PositionRow = r1
        });
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnInsertPivotClick(object sender, RoutedEventArgs e)
    {
        var ws = _workbook.ActiveSheet;
        var model = new SpreadsheetPivotModel
        {
            Name = $"Pivot_{ws.Name}",
            SourceSheet = ws.Name,
            RowFieldColumn = GridControl.SelMinCol,
            ValueFieldColumn = GridControl.SelMaxCol > GridControl.SelMinCol ? GridControl.SelMinCol + 1 : GridControl.SelMinCol + 1,
            TargetSheet = $"集計_{ws.Name}"
        };
        var pSheet = PivotEngine.CreatePivotSheet(ws, model);
        _workbook.Worksheets.Add(pSheet);
        _workbook.ActiveSheetIndex = _workbook.Worksheets.Count - 1;
        _isModified = true;
        BindWorkbook();
        NotifyStateChanged();
    }

    private void OnAddCommentClick(object sender, RoutedEventArgs e)
    {
        var cell = _workbook.ActiveSheet.GetCell(GridControl.ActiveRow, GridControl.ActiveCol);
        cell.Comment = PromptSimple("コメント挿入", "セルコメント:", cell.Comment);
        _isModified = true;
        GridControl.RefreshView();
        UpdateSelectionUi();
        NotifyStateChanged();
    }

    private void OnOpenInsertFunction(object sender, RoutedEventArgs e)
    {
        var dlg = new InsertFunctionDialog { Owner = Window.GetWindow(this) };
        if (dlg.ShowDialog() == true && !string.IsNullOrEmpty(dlg.SelectedFormulaStub))
        {
            FormulaBarBox.Text = dlg.SelectedFormulaStub;
            FormulaBarBox.Focus();
            FormulaBarBox.CaretIndex = FormulaBarBox.Text.Length - 1;
        }
    }

    private void OnAutoSumClick(object sender, RoutedEventArgs e)
    {
        int r = GridControl.ActiveRow;
        int c = GridControl.ActiveCol;
        if (r > 1)
        {
            string top = FormulaEvaluator.ToCellReference(1, c);
            string prev = FormulaEvaluator.ToCellReference(r - 1, c);
            GridControl.ApplyCellInput(r, c, $"=SUM({top}:{prev})");
        }
    }

    private void OnRecalcClick(object sender, RoutedEventArgs e)
    {
        FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
        GridControl.RefreshView();
        UpdateSelectionUi();
        StatusText.Text = "ワークシートを再計算しました。";
    }

    private void OnSortAscClick(object sender, RoutedEventArgs e) => SortColumn(descending: false);
    private void OnSortDescClick(object sender, RoutedEventArgs e) => SortColumn(descending: true);

    private void SortColumn(bool descending)
    {
        var ws = _workbook.ActiveSheet;
        int col = GridControl.ActiveCol;
        int startR = GridControl.SelMaxRow > GridControl.SelMinRow ? GridControl.SelMinRow : 2;
        int endR = GridControl.SelMaxRow > GridControl.SelMinRow ? GridControl.SelMaxRow : ws.MaxRow;
        if (endR <= startR) return;

        var rowsData = new List<List<SpreadsheetCellModel>>();
        for (int r = startR; r <= endR; r++)
        {
            var rowCells = new List<SpreadsheetCellModel>();
            for (int c = 1; c <= ws.MaxColumn; c++)
            {
                var orig = ws.GetCell(r, c);
                rowCells.Add(new SpreadsheetCellModel { Column = c, Value = orig.Value, Formula = orig.Formula, NumberFormat = orig.NumberFormat, IsBold = orig.IsBold, BackgroundColorHex = orig.BackgroundColorHex, TextColorHex = orig.TextColorHex });
            }

            rowsData.Add(rowCells);
        }

        IOrderedEnumerable<List<SpreadsheetCellModel>> sorted = descending
            ? rowsData.OrderByDescending(row => ParseSortKey(row.FirstOrDefault(x => x.Column == col)?.Value))
            : rowsData.OrderBy(row => ParseSortKey(row.FirstOrDefault(x => x.Column == col)?.Value));

        int writeR = startR;
        foreach (var row in sorted)
        {
            foreach (var cell in row)
            {
                var dst = ws.GetCell(writeR, cell.Column);
                dst.Value = cell.Value;
                dst.Formula = cell.Formula;
                dst.NumberFormat = cell.NumberFormat;
                dst.IsBold = cell.IsBold;
                dst.BackgroundColorHex = cell.BackgroundColorHex;
                dst.TextColorHex = cell.TextColorHex;
            }
            writeR++;
        }

        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private static (int Kind, double Num, string Text) ParseSortKey(string? val)
    {
        if (string.IsNullOrEmpty(val)) return (2, 0, string.Empty);
        if (double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out double d)) return (0, d, string.Empty);
        return (1, 0, val);
    }

    private void OnAddDataBarClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.ConditionalFormattingRules.Add(new ConditionalFormattingRuleModel
        {
            RuleKind = ConditionalFormattingRuleKind.DataBar,
            ColumnIndex = GridControl.ActiveCol,
            Value1 = 100000,
            FillColorHex = "107C41"
        });
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnAddValidationClick(object sender, RoutedEventArgs e)
    {
        string raw = PromptSimple("データの入力規則", "許可リスト (カンマ区切り):", "承認,未承認,保留");
        if (string.IsNullOrWhiteSpace(raw)) return;
        _workbook.ActiveSheet.DataValidations.Add(new DataValidationModel
        {
            ColumnIndex = GridControl.ActiveCol,
            AllowedValues = raw.Split(',').Select(s => s.Trim()).ToList()
        });
        _isModified = true;
        NotifyStateChanged();
    }

    private void OnViewNormalClick(object sender, RoutedEventArgs e) => SetViewMode(ExcelViewModeKind.Normal);
    private void OnViewPageLayoutClick(object sender, RoutedEventArgs e) => SetViewMode(ExcelViewModeKind.PageLayout);
    private void OnViewPageBreakClick(object sender, RoutedEventArgs e) => SetViewMode(ExcelViewModeKind.PageBreakPreview);

    /// <summary>
    /// Switches the Excel workspace view mode among Normal, Page Layout, and Page Break Preview.
    /// </summary>
    public void SetViewMode(ExcelViewModeKind mode)
    {
        if (GridControl == null) return;

        GridControl.ViewMode = mode;

        if (ViewNormalBtn != null) ViewNormalBtn.IsChecked = mode == ExcelViewModeKind.Normal;
        if (ViewPageLayoutBtn != null) ViewPageLayoutBtn.IsChecked = mode == ExcelViewModeKind.PageLayout;
        if (ViewPageBreakBtn != null) ViewPageBreakBtn.IsChecked = mode == ExcelViewModeKind.PageBreakPreview;

        if (PageLayoutHeaderBanner != null)
        {
            PageLayoutHeaderBanner.Visibility = mode == ExcelViewModeKind.PageLayout ? Visibility.Visible : Visibility.Collapsed;
        }

        GridControl.Margin = mode == ExcelViewModeKind.PageLayout ? new Thickness(16, 8, 16, 12) : new Thickness(0);

        if (StatusText != null)
        {
            StatusText.Text = mode switch
            {
                ExcelViewModeKind.PageLayout => "ページ レイアウト表示",
                ExcelViewModeKind.PageBreakPreview => "改ページ プレビュー表示",
                _ => "標準表示"
            };
        }
    }

    private void OnToggleGridLines(object sender, RoutedEventArgs e)
    {
        if (_suppressUiSync || GridControl == null || GridLinesToggle == null) return;
        _workbook.ActiveSheet.ShowGridLines = GridLinesToggle.IsChecked == true;
        GridControl.RefreshView();
    }

    private void OnToggleFormulaBar(object sender, RoutedEventArgs e)
    {
        if (_suppressUiSync || FormulaBarRow == null || FormulaBarToggle == null) return;
        FormulaBarRow.Visibility = FormulaBarToggle.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
    }

    private void OnFreezePanesClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.FreezeRow = Math.Max(0, GridControl.ActiveRow - 1);
        _workbook.ActiveSheet.FreezeColumn = Math.Max(0, GridControl.ActiveCol - 1);
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnUnfreezePanesClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.FreezeRow = 0;
        _workbook.ActiveSheet.FreezeColumn = 0;
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnZoomChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (_suppressUiSync || GridControl == null || ZoomLabel == null) return;
        GridControl.ZoomScale = e.NewValue;
        ZoomLabel.Text = $"{Math.Round(e.NewValue * 100)}%";
    }

    private void OnOpenFindReplace(object sender, RoutedEventArgs e)
    {
        if (_findDialog == null || !_findDialog.IsLoaded)
        {
            _findDialog = new FindReplaceDialog { Owner = Window.GetWindow(this) };
            _findDialog.FindNextRequested += (_, req) => FindInSheet(req);
            _findDialog.ReplaceRequested += (_, req) => ReplaceInSheet(req, single: true);
            _findDialog.ReplaceAllRequested += (_, req) => ReplaceInSheet(req, single: false);
            _findDialog.Show();
        }
        else
        {
            _findDialog.Activate();
        }
    }

    private void FindInSheet(FindReplaceRequest req)
    {
        var sc = req.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        foreach (var cell in _workbook.ActiveSheet.Cells.Values.OrderBy(c => c.Row).ThenBy(c => c.Column))
        {
            if ((cell.Row > GridControl.ActiveRow || (cell.Row == GridControl.ActiveRow && cell.Column > GridControl.ActiveCol)) &&
                cell.Value.Contains(req.FindText, sc))
            {
                GridControl.NavigateTo(cell.Row, cell.Column);
                _findDialog?.SetStatus($"{FormulaEvaluator.ToCellReference(cell.Row, cell.Column)} に移動しました。");
                return;
            }
        }

        _findDialog?.SetStatus("これ以降に見つかりませんでした。");
    }

    private void ReplaceInSheet(FindReplaceRequest req, bool single)
    {
        var sc = req.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        int count = 0;
        foreach (var cell in _workbook.ActiveSheet.Cells.Values)
        {
            if (cell.Value.Contains(req.FindText, sc))
            {
                cell.Value = cell.Value.Replace(req.FindText, req.ReplaceText, sc);
                count++;
                if (single) break;
            }
        }

        if (count > 0)
        {
            FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
            _isModified = true;
            GridControl.RefreshView();
            NotifyStateChanged();
        }

        _findDialog?.SetStatus($"{count} セル置換しました。");
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        var pd = new PrintDialog();
        if (pd.ShowDialog() == true)
        {
            pd.PrintVisual(GridControl, DocumentTitle);
        }
    }

    private void OnOpenVbaIdeClick(object sender, RoutedEventArgs e)
    {
        var ide = new VbaIdeWindow(_workbook.VbaModules, workbook: _workbook, onExecutedOrChanged: () =>
        {
            FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
            _isModified = true;
            GridControl.RefreshView();
            NotifyStateChanged();
        })
        {
            Owner = Window.GetWindow(this)
        };
        ide.ShowDialog();
    }

    private void OnRunFirstMacroClick(object sender, RoutedEventArgs e)
    {
        if (_workbook.VbaModules.Count == 0)
        {
            OnOpenVbaIdeClick(sender, e);
            return;
        }

        try
        {
            var rt = new VbaRuntime { Workbook = _workbook };
            VbaEditorService.ExecuteModules(_workbook.VbaModules, null, rt);
            FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
            _isModified = true;
            GridControl.RefreshView();
            NotifyStateChanged();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"マクロエラー:\n{ex.Message}", "KanoAyu VBA", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnOpenBackstageClick(object sender, RoutedEventArgs e)
    {
        string prot = string.IsNullOrEmpty(_workbook.DocumentPassword)
            ? "保護状態: パスワードなし"
            : "保護状態: 🔒 パスワード保護中 (AES-256 Agile)";
        Backstage.RefreshRecentList(_currentFilePath, BuildBookStatsSummary(), prot);
        Backstage.Visibility = Visibility.Visible;
    }

    private void OnBackstageClose(object? s, EventArgs e) => Backstage.Visibility = Visibility.Collapsed;
    private void OnBackstageNew(object? s, EventArgs e) => NewDocument();
    private void OnBackstageOpen(object? s, EventArgs e) => ShowOpenDialog();
    private void OnBackstageOpenRecent(object? s, string path)
    {
        if (RecentFilesService.DetectDocumentKind(path) == DocumentKind.ExcelWorkbook)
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
        var sfd = new SaveFileDialog { Filter = "CSV (*.csv)|*.csv|Lotus 1-2-3 (*.wk1)|*.wk1", FileName = "export.csv" };
        if (sfd.ShowDialog() == true) WorkbookIO.Save(_workbook, sfd.FileName);
    }

    private void OnUndoClick(object sender, RoutedEventArgs e)
    {
        if (_undoStack.Count == 0) return;

        var currentSnap = new Dictionary<string, (string, string, string)>();
        foreach (var kv in _workbook.ActiveSheet.Cells)
        {
            currentSnap[kv.Key] = (kv.Value.Value, kv.Value.Formula, kv.Value.NumberFormat);
        }

        _redoStack.Push(currentSnap);
        RestoreSheetSnapshot(_undoStack.Pop());
        StatusText.Text = "操作を元に戻しました。";
    }

    private void OnRedoClick(object sender, RoutedEventArgs e)
    {
        if (_redoStack.Count == 0) return;
        PushUndoSnapshot();
        RestoreSheetSnapshot(_redoStack.Pop());
        StatusText.Text = "操作をやり直しました。";
    }

    private void OnCopyClick(object sender, RoutedEventArgs e)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        var rows = new List<string>();
        for (int r = GridControl.SelMinRow; r <= GridControl.SelMaxRow; r++)
        {
            var cols = new List<string>();
            for (int c = GridControl.SelMinCol; c <= GridControl.SelMaxCol; c++)
            {
                cols.Add(ws.TryGetCell(r, c)?.Value ?? string.Empty);
            }

            rows.Add(string.Join("\t", cols));
        }

        Clipboard.SetText(string.Join("\r\n", rows));
        StatusText.Text = "選択セルをコピーしました。";
    }

    private void OnCutClick(object sender, RoutedEventArgs e)
    {
        OnCopyClick(sender, e);
        PushUndoSnapshot();
        ApplyToSelection(c => { c.Value = string.Empty; c.Formula = string.Empty; });
        FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
        GridControl.RefreshView();
    }

    private void OnPasteClick(object sender, RoutedEventArgs e)
    {
        if (!Clipboard.ContainsText()) return;
        PushUndoSnapshot();
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        string[] lines = Clipboard.GetText().Replace("\r\n", "\n").Split('\n');

        for (int rOff = 0; rOff < lines.Length; rOff++)
        {
            if (rOff == lines.Length - 1 && string.IsNullOrEmpty(lines[rOff])) break;
            string[] cols = lines[rOff].Split('\t');
            for (int cOff = 0; cOff < cols.Length; cOff++)
            {
                string raw = cols[cOff];
                int tr = GridControl.ActiveRow + rOff;
                int tc = GridControl.ActiveCol + cOff;
                if (raw.StartsWith('=')) ws.SetCellValue(tr, tc, string.Empty, raw);
                else ws.SetCellValue(tr, tc, raw, string.Empty);
            }
        }

        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        UpdateSelectionUi();
        NotifyStateChanged();
    }

    private void OnFontGrowClick(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.FontSizePt = Math.Min(72, c.FontSizePt + 1));
    private void OnFontShrinkClick(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.FontSizePt = Math.Max(6, c.FontSizePt - 1));

    private void OnToggleStrike(object sender, RoutedEventArgs e)
    {
        bool target = !(_workbook.ActiveSheet.TryGetCell(GridControl.ActiveRow, GridControl.ActiveCol)?.IsStrikeThrough ?? false);
        ApplyToSelection(c => c.IsStrikeThrough = target);
    }

    private void OnBorderOuterClick(object sender, RoutedEventArgs e) => ApplyOuterBorder(CellBorderStyleKind.Thin);
    private void OnBorderThickOuterClick(object sender, RoutedEventArgs e) => ApplyOuterBorder(CellBorderStyleKind.Medium);

    private void ApplyOuterBorder(CellBorderStyleKind style)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        int r1 = GridControl.SelMinRow, r2 = GridControl.SelMaxRow;
        int c1 = GridControl.SelMinCol, c2 = GridControl.SelMaxCol;
        var side = new CellBorderSideModel { Style = style, ColorHex = "000000" };

        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                SpreadsheetCellModel cell = ws.GetCell(r, c);
                if (r == r1) cell.Borders.Top = side.Clone();
                if (r == r2) cell.Borders.Bottom = side.Clone();
                if (c == c1) cell.Borders.Left = side.Clone();
                if (c == c2) cell.Borders.Right = side.Clone();
            }
        }

        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnBorderDoubleBottomClick(object sender, RoutedEventArgs e)
    {
        ApplyToSelection(c => c.Borders.Bottom = new CellBorderSideModel { Style = CellBorderStyleKind.Double, ColorHex = "000000" });
    }

    private void OnVAlignTop(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.VerticalAlignment = VerticalAlignmentKind.Top);
    private void OnVAlignMiddle(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.VerticalAlignment = VerticalAlignmentKind.Middle);
    private void OnVAlignBottom(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.VerticalAlignment = VerticalAlignmentKind.Bottom);

    private void OnQuickCurrencyClick(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.NumberFormat = "¥#,##0");
    private void OnQuickPercentClick(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.NumberFormat = "0.0%");
    private void OnQuickCommaClick(object sender, RoutedEventArgs e) => ApplyToSelection(c => c.NumberFormat = "#,##0");

    private void OnDecimalIncClick(object sender, RoutedEventArgs e) => AdjustDecimals(1);
    private void OnDecimalDecClick(object sender, RoutedEventArgs e) => AdjustDecimals(-1);

    private void AdjustDecimals(int delta)
    {
        ApplyToSelection(c =>
        {
            int cur = CountDecimalPlaces(c.NumberFormat);
            int next = Math.Clamp(cur + delta, 0, 6);
            c.NumberFormat = next == 0 ? "#,##0" : "#,##0." + new string('0', next);
        });
    }

    private static int CountDecimalPlaces(string fmt)
    {
        if (string.IsNullOrEmpty(fmt)) return 0;
        int dot = fmt.IndexOf('.');
        if (dot < 0) return 0;
        int cnt = 0;
        for (int i = dot + 1; i < fmt.Length && fmt[i] == '0'; i++) cnt++;
        return cnt;
    }

    private void OnInsertRowClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        ShiftWorksheetRows(GridControl.ActiveRow, 1);
    }

    private void OnDeleteRowClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        ShiftWorksheetRows(GridControl.ActiveRow, -1);
    }

    private void ShiftWorksheetRows(int pivotRow, int delta)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        var rebuilt = new Dictionary<string, SpreadsheetCellModel>();

        foreach (SpreadsheetCellModel cell in ws.Cells.Values)
        {
            if (delta < 0 && cell.Row == pivotRow) continue;
            int newRow = cell.Row >= pivotRow ? cell.Row + delta : cell.Row;
            if (newRow < 1) continue;
            cell.Row = newRow;
            rebuilt[$"{cell.Row}:{cell.Column}"] = cell;
        }

        ws.Cells = rebuilt;
        ws.MaxRow = Math.Max(50, ws.MaxRow + delta);
        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnInsertColClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        ShiftWorksheetCols(GridControl.ActiveCol, 1);
    }

    private void OnDeleteColClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        ShiftWorksheetCols(GridControl.ActiveCol, -1);
    }

    private void ShiftWorksheetCols(int pivotCol, int delta)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        var rebuilt = new Dictionary<string, SpreadsheetCellModel>();

        foreach (SpreadsheetCellModel cell in ws.Cells.Values)
        {
            if (delta < 0 && cell.Column == pivotCol) continue;
            int newCol = cell.Column >= pivotCol ? cell.Column + delta : cell.Column;
            if (newCol < 1) continue;
            cell.Column = newCol;
            rebuilt[$"{cell.Row}:{cell.Column}"] = cell;
        }

        ws.Cells = rebuilt;
        ws.MaxColumn = Math.Max(15, ws.MaxColumn + delta);
        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnAutoFitColsClick(object sender, RoutedEventArgs e)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        for (int c = GridControl.SelMinCol; c <= GridControl.SelMaxCol; c++)
        {
            double maxChars = 6.0;
            foreach (SpreadsheetCellModel cell in ws.Cells.Values.Where(x => x.Column == c))
            {
                string disp = CellFormatter.FormatValue(cell.Value, cell.NumberFormat);
                if (string.IsNullOrEmpty(disp)) continue;
                double weight = disp.Sum(ch => ch > 127 ? 1.85 : 1.0);
                if (weight + 2.5 > maxChars) maxChars = weight + 2.5;
            }

            ws.ColumnWidths[c] = Math.Clamp(maxChars, 6.0, 55.0);
        }

        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
        StatusText.Text = "選択列の幅を自動調整しました。";
    }

    private void OnOpenClearMenu(object sender, RoutedEventArgs e)
    {
        if (ClearCellMenuBtn.ContextMenu == null) return;
        ClearCellMenuBtn.ContextMenu.PlacementTarget = ClearCellMenuBtn;
        ClearCellMenuBtn.ContextMenu.IsOpen = true;
    }

    private void OnClearMenuItem(object sender, RoutedEventArgs e)
    {
        if (sender is not MenuItem mi || mi.Tag is not string mode) return;
        PushUndoSnapshot();

        ApplyToSelection(c =>
        {
            if (mode is "All" or "Content")
            {
                c.Value = string.Empty;
                c.Formula = string.Empty;
            }

            if (mode is "All" or "Format")
            {
                c.IsBold = false;
                c.IsItalic = false;
                c.IsUnderline = false;
                c.IsStrikeThrough = false;
                c.BackgroundColorHex = string.Empty;
                c.TextColorHex = string.Empty;
                c.NumberFormat = string.Empty;
                c.Borders = new CellBordersModel();
            }
        });
        FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
        GridControl.RefreshView();
    }

    private void OnFillSeriesClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        int r1 = GridControl.SelMinRow, r2 = GridControl.SelMaxRow;
        int c1 = GridControl.SelMinCol, c2 = GridControl.SelMaxCol;
        if (r1 == r2 && c1 == c2) r2 = r1 + 9;

        double startVal = double.TryParse(ws.TryGetCell(r1, c1)?.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double sv) ? sv : 1.0;
        bool vertical = (r2 - r1) >= (c2 - c1);

        if (vertical)
        {
            for (int r = r1; r <= r2; r++)
            {
                ws.SetCellValue(r, c1, (startVal + (r - r1)).ToString(CultureInfo.InvariantCulture));
            }
        }
        else
        {
            for (int c = c1; c <= c2; c++)
            {
                ws.SetCellValue(r1, c, (startVal + (c - c1)).ToString(CultureInfo.InvariantCulture));
            }
        }

        FormulaEvaluator.RecalculateSheet(ws, _workbook);
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnInsertBarChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Bar);
    private void OnInsertScatterChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Scatter);
    private void OnInsertAreaChart(object sender, RoutedEventArgs e) => AddChart(OfficeChartKind.Area);

    private void OnInsertImageClick(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog { Filter = "画像ファイル (*.png;*.jpg;*.bmp)|*.png;*.jpg;*.bmp" };
        if (ofd.ShowDialog() != true) return;

        _workbook.ActiveSheet.Shapes.Add(new SpreadsheetShapeModel
        {
            FromRow = GridControl.ActiveRow,
            FromCol = GridControl.ActiveCol,
            ToRow = GridControl.ActiveRow + 8,
            ToCol = GridControl.ActiveCol + 4,
            ImageData = File.ReadAllBytes(ofd.FileName),
            HasFill = false,
            HasOutline = false
        });
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnInsertTextShapeClick(object sender, RoutedEventArgs e)
    {
        string text = PromptSimple("図形テキストの挿入", "図形に表示するテキスト:", "注記・メモ");
        if (string.IsNullOrWhiteSpace(text)) return;

        _workbook.ActiveSheet.Shapes.Add(new SpreadsheetShapeModel
        {
            FromRow = GridControl.ActiveRow,
            FromCol = GridControl.ActiveCol,
            ToRow = GridControl.ActiveRow + 3,
            ToCol = GridControl.ActiveCol + 3,
            PresetGeometry = "roundRect",
            HasFill = true,
            FillColorHex = "EFF6FF",
            HasOutline = true,
            OutlineColorHex = "1D4ED8",
            Text = text
        });
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnInsertHyperlinkClick(object sender, RoutedEventArgs e)
    {
        var cell = _workbook.ActiveSheet.GetCell(GridControl.ActiveRow, GridControl.ActiveCol);
        string url = PromptSimple("ハイパーリンク設定", "URL:", string.IsNullOrEmpty(cell.HyperlinkUrl) ? "https://" : cell.HyperlinkUrl);
        if (string.IsNullOrWhiteSpace(url) || url == "https://") return;

        cell.HyperlinkUrl = url.Trim();
        if (string.IsNullOrEmpty(cell.Value)) cell.Value = url.Trim();
        cell.TextColorHex = "0563C1";
        cell.IsUnderline = true;
        _isModified = true;
        GridControl.RefreshView();
        NotifyStateChanged();
    }

    private void OnPagePortraitClick(object sender, RoutedEventArgs e) { _workbook.ActiveSheet.IsLandscape = false; _isModified = true; GridControl.RefreshView(); }
    private void OnPageLandscapeClick(object sender, RoutedEventArgs e) { _workbook.ActiveSheet.IsLandscape = true; _isModified = true; GridControl.RefreshView(); }

    private void OnPageScaleTagClick(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && int.TryParse(btn.Tag?.ToString(), out int pct))
        {
            _workbook.ActiveSheet.PageScalePercent = pct;
            _isModified = true;
            GridControl.RefreshView();
            StatusText.Text = $"印刷拡大縮小を {pct}% に設定しました。";
        }
    }

    private void OnSetPrintAreaClick(object sender, RoutedEventArgs e)
    {
        string r1 = FormulaEvaluator.ToCellReference(GridControl.SelMinRow, GridControl.SelMinCol);
        string r2 = FormulaEvaluator.ToCellReference(GridControl.SelMaxRow, GridControl.SelMaxCol);
        _workbook.ActiveSheet.PrintArea = $"{r1}:{r2}";
        _isModified = true;
        GridControl.RefreshView();
        StatusText.Text = $"印刷範囲を {r1}:{r2} に設定しました。";
    }

    private void OnClearPrintAreaClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.PrintArea = string.Empty;
        _isModified = true;
        GridControl.RefreshView();
        StatusText.Text = "印刷範囲をクリアしました。";
    }

    private void OnInsertPageBreakClick(object sender, RoutedEventArgs e)
    {
        int r = Math.Max(1, GridControl.ActiveRow - 1);
        if (!_workbook.ActiveSheet.ManualRowBreaks.Contains(r)) _workbook.ActiveSheet.ManualRowBreaks.Add(r);
        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnClearPageBreaksClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.ManualRowBreaks.Clear();
        _workbook.ActiveSheet.ManualColBreaks.Clear();
        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnQuickFuncTagClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string fn) return;
        int r = GridControl.ActiveRow;
        int c = GridControl.ActiveCol;
        if (r <= 1) return;

        PushUndoSnapshot();
        string top = FormulaEvaluator.ToCellReference(1, c);
        string prev = FormulaEvaluator.ToCellReference(r - 1, c);
        GridControl.ApplyCellInput(r, c, $"={fn}({top}:{prev})");
    }

    private void OnDefineNameClick(object sender, RoutedEventArgs e)
    {
        string r1 = FormulaEvaluator.ToCellReference(GridControl.SelMinRow, GridControl.SelMinCol);
        string r2 = FormulaEvaluator.ToCellReference(GridControl.SelMaxRow, GridControl.SelMaxCol);
        string rangeRef = $"{_workbook.ActiveSheet.Name}!{r1}:{r2}";
        string name = PromptSimple("名前の定義", $"範囲 {rangeRef} の定義名:", "MyRange");
        if (string.IsNullOrWhiteSpace(name)) return;

        _workbook.DefinedNames[name.Trim()] = rangeRef;
        _isModified = true;
        NotifyStateChanged();
        StatusText.Text = $"定義名「{name.Trim()}」= {rangeRef} を登録しました。";
    }

    private void OnToggleShowFormulas(object sender, RoutedEventArgs e)
    {
        GridControl.ShowFormulas = ShowFormulasToggle?.IsChecked == true;
        StatusText.Text = GridControl.ShowFormulas ? "数式表示モード: ON" : "数式表示モード: OFF";
    }

    private void OnToggleAutoFilter(object sender, RoutedEventArgs e)
    {
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        if (AutoFilterToggle?.IsChecked == true)
        {
            int c2 = Math.Max(GridControl.SelMaxCol, Math.Min(ws.MaxColumn, GridControl.SelMinCol + 4));
            int r2 = Math.Max(GridControl.SelMaxRow, ws.MaxRow);
            ws.AutoFilterRange = $"{FormulaEvaluator.ToCellReference(GridControl.SelMinRow, GridControl.SelMinCol)}:{FormulaEvaluator.ToCellReference(r2, c2)}";
        }
        else
        {
            ws.AutoFilterRange = string.Empty;
            ws.HiddenRows.Clear();
        }

        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnFilterRowsDialogClick(object sender, RoutedEventArgs e)
    {
        string keyword = PromptSimple("行の抽出フィルター", $"列 {GridControl.ActiveCol} に含むキーワード (空欄で解除):", string.Empty);
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        ws.HiddenRows.Clear();

        if (!string.IsNullOrWhiteSpace(keyword))
        {
            int headerRow = GridControl.SelMinRow;
            int col = GridControl.ActiveCol;
            int maxR = ws.Cells.Values.Select(c => c.Row).DefaultIfEmpty(headerRow).Max();
            for (int r = headerRow + 1; r <= maxR; r++)
            {
                string val = ws.TryGetCell(r, col)?.Value ?? string.Empty;
                if (!val.Contains(keyword.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    ws.HiddenRows.Add(r);
                }
            }
        }

        GridControl.RefreshView();
        StatusText.Text = ws.HiddenRows.Count > 0 ? $"フィルター適用: {ws.HiddenRows.Count} 行を非表示にしました。" : "フィルターを解除しました。";
    }

    private void OnUnhideAllRowsClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.HiddenRows.Clear();
        _workbook.ActiveSheet.HiddenColumns.Clear();
        GridControl.RefreshView();
        StatusText.Text = "非表示の行・列をすべて再表示しました。";
    }

    private void OnRemoveDuplicatesClick(object sender, RoutedEventArgs e)
    {
        PushUndoSnapshot();
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        int col = GridControl.ActiveCol;
        int r1 = GridControl.SelMinRow;
        int r2 = GridControl.SelMaxRow > r1 ? GridControl.SelMaxRow : ws.Cells.Values.Select(c => c.Row).DefaultIfEmpty(r1).Max();

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int removed = 0;

        for (int r = r1; r <= r2; r++)
        {
            string val = ws.TryGetCell(r, col)?.Value ?? string.Empty;
            if (string.IsNullOrEmpty(val)) continue;
            if (!seen.Add(val))
            {
                foreach (var key in ws.Cells.Keys.Where(k => k.StartsWith($"{r}:", StringComparison.Ordinal)).ToList())
                {
                    ws.Cells.Remove(key);
                }
                removed++;
            }
        }

        _isModified = true;
        GridControl.RefreshView();
        StatusText.Text = $"重複の削除: {removed} 行の重複データをクリアしました。";
    }

    private void OnTextToColumnsClick(object sender, RoutedEventArgs e)
    {
        string delim = PromptSimple("区切り位置", "区切り文字 (例: , または スペース):", ",");
        if (string.IsNullOrEmpty(delim)) return;

        PushUndoSnapshot();
        SpreadsheetWorksheetModel ws = _workbook.ActiveSheet;
        char sep = delim[0];
        for (int r = GridControl.SelMinRow; r <= GridControl.SelMaxRow; r++)
        {
            string raw = ws.TryGetCell(r, GridControl.ActiveCol)?.Value ?? string.Empty;
            if (!raw.Contains(sep)) continue;
            string[] parts = raw.Split(sep);
            for (int i = 0; i < parts.Length; i++)
            {
                ws.SetCellValue(r, GridControl.ActiveCol + i, parts[i].Trim());
            }
        }

        _isModified = true;
        GridControl.RefreshView();
        StatusText.Text = "区切り位置による分割を完了しました。";
    }

    private void OnAddColorScaleClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.ConditionalFormattingRules.Add(new ConditionalFormattingRuleModel
        {
            RuleKind = ConditionalFormattingRuleKind.ColorScale,
            ColumnIndex = GridControl.ActiveCol,
            Value1 = 100
        });
        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnAddGreaterThanRuleClick(object sender, RoutedEventArgs e)
    {
        string s = PromptSimple("条件付き書式 (指定値より大)", "しきい値となる数値:", "100");
        if (!double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double threshold)) return;

        _workbook.ActiveSheet.ConditionalFormattingRules.Add(new ConditionalFormattingRuleModel
        {
            RuleKind = ConditionalFormattingRuleKind.GreaterThan,
            ColumnIndex = GridControl.ActiveCol,
            Value1 = threshold,
            FillColorHex = "FFC7CE",
            TextColorHex = "9C0006"
        });
        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnClearCfRulesClick(object sender, RoutedEventArgs e)
    {
        _workbook.ActiveSheet.ConditionalFormattingRules.Clear();
        _isModified = true;
        GridControl.RefreshView();
    }

    private void OnDeleteCommentClick(object sender, RoutedEventArgs e)
    {
        ApplyToSelection(c => c.Comment = string.Empty);
        UpdateSelectionUi();
    }

    private void OnPasswordProtectClick(object sender, RoutedEventArgs e) => OpenPasswordDialog();

    private void OpenPasswordDialog()
    {
        var dlg = new PasswordDialog(PasswordDialogMode.ConfigureProtection, DocumentTitle, _workbook.DocumentPassword);
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() != true) return;

        if (dlg.Outcome == PasswordDialogOutcome.Cleared)
        {
            _workbook.DocumentPassword = string.Empty;
            _isModified = true;
            NotifyStateChanged();
            StatusText.Text = "ブックのパスワード保護を解除しました。";
            return;
        }

        if (dlg.Outcome == PasswordDialogOutcome.Applied)
        {
            _workbook.DocumentPassword = dlg.EnteredPassword;
            _isModified = true;
            NotifyStateChanged();
            StatusText.Text = "🔒 ブックにパスワード保護を設定しました（保存時に暗号化されます）。";
        }
    }

    private void OnVersionHistoryClick(object sender, RoutedEventArgs e) => OpenHistoryDialog();

    private void OpenHistoryDialog()
    {
        var lines = _workbook.Worksheets.SelectMany(ws =>
            new[] { $"[{ws.Name}]" }.Concat(
                ws.Cells.Values.OrderBy(x => x.Row).ThenBy(x => x.Column).Take(120)
                    .Where(c => !string.IsNullOrEmpty(c.Value) || !string.IsNullOrEmpty(c.Formula))
                    .Select(c => $"  {FormulaEvaluator.ToCellReference(c.Row, c.Column)}: {(string.IsNullOrEmpty(c.Formula) ? c.Value : $"{c.Formula} => {c.Value}")}")));

        var dlg = new VersionHistoryDialog(
            _currentFilePath,
            DocumentKind.ExcelWorkbook,
            BuildBookStatsSummary(),
            string.Join("\n", lines),
            _workbook.DocumentPassword,
            () => Save());
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() == true && dlg.RestoredVersion && !string.IsNullOrEmpty(_currentFilePath))
        {
            LoadFile(_currentFilePath);
            StatusText.Text = "選択したバージョンに復元しました。";
        }
    }

    private string PromptSimple(string title, string label, string defaultVal)
    {
        var win = new Window
        {
            Title = title,
            Width = 360,
            Height = 150,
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

    private void OnCloseAddinPane(object? sender, EventArgs e) => AddinHostPane.Visibility = Visibility.Collapsed;

    private async void OnAddinManagerClick(object sender, RoutedEventArgs e)
    {
        await AddinRibbonHelper.OpenManagerAsync(
            this,
            OfficeHostKind.Excel,
            RefreshAddinRibbon,
            entry => LaunchExcelAddin(entry, null));

        FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
        GridControl.RefreshView();
    }

    private void RefreshAddinRibbon()
    {
        AddinRibbonHelper.PopulateButtons(
            AddinButtonsPanel,
            OfficeHostKind.Excel,
            TryFindResource("RibbonButtonStyle") as Style,
            (entry, cmd) => _ = LaunchExcelAddin(entry, cmd));
    }

    private async Task LaunchExcelAddin(OfficeAddinEntry entry, OfficeAddinCommandModel? cmd)
    {
        if (entry.Kind == OfficeAddinKind.WebManifest)
        {
            AddinHostPane.Visibility = Visibility.Visible;
            await AddinHostPane.LoadAddinAsync(entry, cmd);
            return;
        }

        if (AddinRibbonHelper.TryRunVbaAddin(entry, mods =>
        {
            var rt = new VbaRuntime { Workbook = _workbook };
            VbaEditorService.ExecuteModules(mods, null, rt);
        }))
        {
            FormulaEvaluator.RecalculateSheet(_workbook.ActiveSheet, _workbook);
            _isModified = true;
            GridControl.RefreshView();
            NotifyStateChanged();
        }
    }
}
