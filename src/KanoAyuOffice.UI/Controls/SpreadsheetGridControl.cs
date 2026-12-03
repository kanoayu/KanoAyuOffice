using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.UI.Controls;

public enum ExcelViewModeKind
{
    Normal,
    PageLayout,
    PageBreakPreview
}

public sealed class SpreadsheetGridControl : Grid
{
    private const double RowHeaderWidth = 48.0;
    private const double ColHeaderHeight = 24.0;
    private const double DefaultColWidthPx = 86.0;
    private const double DefaultRowHeightPx = 22.0;

    private readonly GridViewport _viewport;
    private readonly ScrollBar _vScroll;
    private readonly ScrollBar _hScroll;
    private readonly TextBox _editorBox;

    private SpreadsheetWorkbookModel _workbook = new();
    private SpreadsheetWorksheetModel _worksheet = new();

    private int _scrollRow = 1;
    private int _scrollCol = 1;
    private int _activeRow = 1;
    private int _activeCol = 1;
    private int _selAnchorRow = 1;
    private int _selAnchorCol = 1;
    private int _selEndRow = 1;
    private int _selEndCol = 1;
    private double _zoomScale = 1.0;
    private ExcelViewModeKind _viewMode = ExcelViewModeKind.Normal;
    private bool _showFormulas;

    private bool _isEditing;
    private int _editRow;
    private int _editCol;
    private bool _isDragSelecting;
    private bool _isFillDragging;
    private int _fillTargetEndRow;
    private int _fillTargetEndCol;
    private int _resizingCol = -1;
    private int _resizingRow = -1;
    private double _resizeStartCoord;
    private double _resizeStartSize;

    private readonly Dictionary<string, Color> _colorCache = new(StringComparer.OrdinalIgnoreCase);

    public SpreadsheetWorkbookModel Workbook => _workbook;
    public SpreadsheetWorksheetModel Worksheet => _worksheet;

    public int ActiveRow => _activeRow;
    public int ActiveCol => _activeCol;
    public int SelMinRow => Math.Min(_selAnchorRow, _selEndRow);
    public int SelMaxRow => Math.Max(_selAnchorRow, _selEndRow);
    public int SelMinCol => Math.Min(_selAnchorCol, _selEndCol);
    public int SelMaxCol => Math.Max(_selAnchorCol, _selEndCol);

    public ExcelViewModeKind ViewMode
    {
        get => _viewMode;
        set
        {
            _viewMode = value;
            _viewport.InvalidateVisual();
        }
    }

    public double ZoomScale
    {
        get => _zoomScale;
        set
        {
            _zoomScale = Math.Clamp(value, 0.5, 2.0);
            _viewport.InvalidateVisual();
        }
    }

    public bool ShowFormulas
    {
        get => _showFormulas;
        set
        {
            _showFormulas = value;
            _viewport.InvalidateVisual();
        }
    }

    public event EventHandler? SelectionChanged;
    public event EventHandler? CellCommitted;

    public SpreadsheetGridControl()
    {
        Background = Brushes.White;
        Focusable = true;
        ClipToBounds = true;

        RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

        _viewport = new GridViewport(this);
        SetRow(_viewport, 0);
        SetColumn(_viewport, 0);
        Children.Add(_viewport);

        _vScroll = new ScrollBar { Orientation = Orientation.Vertical, Minimum = 1, Maximum = 500, SmallChange = 1, LargeChange = 12, Value = 1 };
        _vScroll.ValueChanged += (_, _) =>
        {
            int minRow = Math.Max(1, _worksheet.FreezeRow + 1);
            int target = Math.Max(minRow, (int)Math.Round(_vScroll.Value));
            if (target != _scrollRow)
            {
                _scrollRow = target;
                RepositionEditorIfActive();
                _viewport.InvalidateVisual();
            }
        };
        SetRow(_vScroll, 0);
        SetColumn(_vScroll, 1);
        Children.Add(_vScroll);

        _hScroll = new ScrollBar { Orientation = Orientation.Horizontal, Minimum = 1, Maximum = 100, SmallChange = 1, LargeChange = 5, Value = 1 };
        _hScroll.ValueChanged += (_, _) =>
        {
            int minCol = Math.Max(1, _worksheet.FreezeColumn + 1);
            int target = Math.Max(minCol, (int)Math.Round(_hScroll.Value));
            if (target != _scrollCol)
            {
                _scrollCol = target;
                RepositionEditorIfActive();
                _viewport.InvalidateVisual();
            }
        };
        SetRow(_hScroll, 1);
        SetColumn(_hScroll, 0);
        Children.Add(_hScroll);

        var corner = new Border { Background = new SolidColorBrush(Color.FromRgb(243, 244, 246)) };
        SetRow(corner, 1);
        SetColumn(corner, 1);
        Children.Add(corner);

        _editorBox = new TextBox
        {
            Visibility = Visibility.Collapsed,
            BorderBrush = new SolidColorBrush(Color.FromRgb(16, 124, 65)),
            BorderThickness = new Thickness(2),
            Padding = new Thickness(3, 1, 3, 1),
            FontFamily = new FontFamily("Yu Gothic UI"),
            FontSize = 12,
            AcceptsReturn = false,
            VerticalContentAlignment = VerticalAlignment.Center
        };
        _editorBox.PreviewKeyDown += OnEditorPreviewKeyDown;
        _editorBox.LostFocus += (_, _) => CommitEdit();
        SetRow(_editorBox, 0);
        SetColumn(_editorBox, 0);
        _editorBox.HorizontalAlignment = HorizontalAlignment.Left;
        _editorBox.VerticalAlignment = VerticalAlignment.Top;
        Children.Add(_editorBox);
    }

    public void Bind(SpreadsheetWorkbookModel workbook, SpreadsheetWorksheetModel worksheet)
    {
        if (_isEditing) CancelEdit();
        _workbook = workbook;
        _worksheet = worksheet;
        _activeRow = 1;
        _activeCol = 1;
        _selAnchorRow = 1;
        _selAnchorCol = 1;
        _selEndRow = 1;
        _selEndCol = 1;
        _scrollRow = Math.Max(1, worksheet.FreezeRow + 1);
        _scrollCol = Math.Max(1, worksheet.FreezeColumn + 1);

        SyncScrollBounds();
        _viewport.InvalidateVisual();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void RefreshView()
    {
        SyncScrollBounds();
        _viewport.InvalidateVisual();
    }

    public void NavigateTo(int row, int col)
    {
        row = Math.Max(1, row);
        col = Math.Max(1, col);
        _activeRow = row;
        _activeCol = col;
        _selAnchorRow = row;
        _selAnchorCol = col;
        _selEndRow = row;
        _selEndCol = col;

        EnsureCellVisible(row, col);
        _viewport.InvalidateVisual();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void BeginEdit(string? overrideText = null)
    {
        if (_isEditing) return;
        _editRow = _activeRow;
        _editCol = _activeCol;
        var cell = _worksheet.GetCell(_editRow, _editCol);
        _editorBox.Text = overrideText ?? (!string.IsNullOrEmpty(cell.Formula) ? cell.Formula : cell.Value);
        _isEditing = true;
        PositionEditor(_editRow, _editCol);
        _editorBox.Visibility = Visibility.Visible;
        _editorBox.Focus();
        _editorBox.CaretIndex = _editorBox.Text.Length;
    }

    public void CommitEdit()
    {
        if (!_isEditing) return;
        _isEditing = false;
        _editorBox.Visibility = Visibility.Collapsed;

        string newText = _editorBox.Text ?? string.Empty;
        ApplyCellInput(_editRow, _editCol, newText);
        Focus();
    }

    public void CancelEdit()
    {
        _isEditing = false;
        _editorBox.Visibility = Visibility.Collapsed;
        Focus();
    }

    public void ApplyCellInput(int row, int col, string text)
    {
        var cell = _worksheet.GetCell(row, col);
        if (text.StartsWith('='))
        {
            cell.Formula = text;
            cell.Value = text;
        }
        else
        {
            cell.Formula = string.Empty;
            cell.Value = text;
        }

        _worksheet.MaxRow = Math.Max(_worksheet.MaxRow, row);
        _worksheet.MaxColumn = Math.Max(_worksheet.MaxColumn, col);

        FormulaEvaluator.RecalculateSheet(_worksheet, _workbook);
        _viewport.InvalidateVisual();
        CellCommitted?.Invoke(this, EventArgs.Empty);
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void SyncScrollBounds()
    {
        _vScroll.Minimum = Math.Max(1, _worksheet.FreezeRow + 1);
        _vScroll.Maximum = Math.Max(200, _worksheet.MaxRow + 40);
        _vScroll.Value = Math.Clamp(_scrollRow, _vScroll.Minimum, _vScroll.Maximum);

        _hScroll.Minimum = Math.Max(1, _worksheet.FreezeColumn + 1);
        _hScroll.Maximum = Math.Max(50, _worksheet.MaxColumn + 15);
        _hScroll.Value = Math.Clamp(_scrollCol, _hScroll.Minimum, _hScroll.Maximum);
    }

    private void EnsureCellVisible(int row, int col)
    {
        if (row > _worksheet.FreezeRow)
        {
            if (row < _scrollRow) _scrollRow = row;
            else if (row > _scrollRow + 18) _scrollRow = Math.Max(_worksheet.FreezeRow + 1, row - 10);
            _vScroll.Value = Math.Clamp(_scrollRow, _vScroll.Minimum, _vScroll.Maximum);
        }

        if (col > _worksheet.FreezeColumn)
        {
            if (col < _scrollCol) _scrollCol = col;
            else if (col > _scrollCol + 8) _scrollCol = Math.Max(_worksheet.FreezeColumn + 1, col - 4);
            _hScroll.Value = Math.Clamp(_scrollCol, _hScroll.Minimum, _hScroll.Maximum);
        }
    }

    private double GetColWidthPx(int col)
    {
        if (_worksheet.HiddenColumns.Contains(col)) return 0.0;

        double w = _worksheet.ColumnWidths.TryGetValue(col, out double cw) && cw > 0
            ? cw
            : (_worksheet.DefaultColumnWidth > 0 ? _worksheet.DefaultColumnWidth : 8.43);

        double basePx = w >= 1.5 ? w * 7.8 + 4.0 : w * 7.8;
        return Math.Max(8.0, basePx * _zoomScale);
    }

    private double GetRowHeightPx(int row)
    {
        if (_worksheet.HiddenRows.Contains(row)) return 0.0;

        double h = _worksheet.RowHeights.TryGetValue(row, out double rh) && rh > 0
            ? rh
            : (_worksheet.DefaultRowHeightPt > 0 ? _worksheet.DefaultRowHeightPt : 15.0);

        return Math.Max(14.0, h * (96.0 / 72.0) * _zoomScale);
    }

    private readonly record struct AxisBand(int Index, double Start, double Size, bool IsFrozen);

    private List<AxisBand> ComputeVisibleColumns(double viewW)
    {
        var list = new List<AxisBand>();
        double x = RowHeaderWidth;
        int freezeC = Math.Max(0, _worksheet.FreezeColumn);

        for (int c = 1; c <= freezeC && x < viewW; c++)
        {
            if (_worksheet.HiddenColumns.Contains(c)) continue;
            double w = GetColWidthPx(c);
            list.Add(new AxisBand(c, x, w, true));
            x += w;
        }

        int startScrollC = Math.Max(freezeC + 1, _scrollCol);
        for (int c = startScrollC; c <= 16384 && x < viewW; c++)
        {
            if (_worksheet.HiddenColumns.Contains(c)) continue;
            double w = GetColWidthPx(c);
            list.Add(new AxisBand(c, x, w, false));
            x += w;
        }

        return list;
    }

    private List<AxisBand> ComputeVisibleRows(double viewH)
    {
        var list = new List<AxisBand>();
        double y = ColHeaderHeight;
        int freezeR = Math.Max(0, _worksheet.FreezeRow);

        for (int r = 1; r <= freezeR && y < viewH; r++)
        {
            if (_worksheet.HiddenRows.Contains(r)) continue;
            double h = GetRowHeightPx(r);
            list.Add(new AxisBand(r, y, h, true));
            y += h;
        }

        int startScrollR = Math.Max(freezeR + 1, _scrollRow);
        for (int r = startScrollR; r <= 1048576 && y < viewH; r++)
        {
            if (_worksheet.HiddenRows.Contains(r)) continue;
            double h = GetRowHeightPx(r);
            list.Add(new AxisBand(r, y, h, false));
            y += h;
        }

        return list;
    }

    private void RepositionEditorIfActive()
    {
        if (_isEditing)
        {
            PositionEditor(_editRow, _editCol);
        }
    }

    private void PositionEditor(int row, int col)
    {
        var cols = ComputeVisibleColumns(_viewport.ActualWidth);
        var rows = ComputeVisibleRows(_viewport.ActualHeight);
        var cBand = cols.FirstOrDefault(x => x.Index == col);
        var rBand = rows.FirstOrDefault(y => y.Index == row);
        if (cBand.Index != col || rBand.Index != row)
        {
            _editorBox.Margin = new Thickness(-9999, -9999, 0, 0);
            return;
        }

        _editorBox.Margin = new Thickness(cBand.Start, rBand.Start, 0, 0);
        _editorBox.Width = Math.Max(cBand.Size, 90);
        _editorBox.Height = Math.Max(rBand.Size, 22);
    }

    private void OnEditorPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            e.Handled = true;
            CommitEdit();
            NavigateTo(_activeRow + 1, _activeCol);
        }
        else if (e.Key == Key.Tab)
        {
            e.Handled = true;
            CommitEdit();
            NavigateTo(_activeRow, _activeCol + 1);
        }
        else if (e.Key == Key.Escape)
        {
            e.Handled = true;
            CancelEdit();
        }
    }

    protected override void OnPreviewMouseWheel(MouseWheelEventArgs e)
    {
        base.OnPreviewMouseWheel(e);
        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            ZoomScale += e.Delta > 0 ? 0.1 : -0.1;
            e.Handled = true;
            return;
        }

        int delta = e.Delta > 0 ? -3 : 3;
        int minRow = Math.Max(1, _worksheet.FreezeRow + 1);
        _vScroll.Value = Math.Max(minRow, _vScroll.Value + delta);
        e.Handled = true;
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (_isEditing)
        {
            base.OnPreviewKeyDown(e);
            return;
        }

        bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
        bool shift = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;

        if (ctrl && e.Key == Key.C) { CopySelectionToClipboard(cut: false); e.Handled = true; return; }
        if (ctrl && e.Key == Key.X) { CopySelectionToClipboard(cut: true); e.Handled = true; return; }
        if (ctrl && e.Key == Key.V) { PasteFromClipboard(); e.Handled = true; return; }

        switch (e.Key)
        {
            case Key.F2:
                BeginEdit();
                e.Handled = true;
                return;
            case Key.Delete:
            case Key.Back:
                ClearSelectionContents();
                e.Handled = true;
                return;
            case Key.Up:
                MoveActive(-1, 0, shift);
                e.Handled = true;
                return;
            case Key.Down:
                MoveActive(1, 0, shift);
                e.Handled = true;
                return;
            case Key.Left:
                MoveActive(0, -1, shift);
                e.Handled = true;
                return;
            case Key.Right:
                MoveActive(0, 1, shift);
                e.Handled = true;
                return;
            case Key.Enter:
                MoveActive(shift ? -1 : 1, 0, false);
                e.Handled = true;
                return;
            case Key.Tab:
                MoveActive(0, shift ? -1 : 1, false);
                e.Handled = true;
                return;
            case Key.Home:
                MoveActive(ctrl ? -_activeRow + 1 : 0, -_activeCol + 1, shift);
                e.Handled = true;
                return;
        }

        base.OnPreviewKeyDown(e);
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (_isEditing || string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        BeginEdit(e.Text);
        e.Handled = true;
    }

    private void MoveActive(int dRow, int dCol, bool extendSelection)
    {
        int newR = Math.Max(1, _activeRow + dRow);
        int newC = Math.Max(1, _activeCol + dCol);
        _activeRow = newR;
        _activeCol = newC;
        if (!extendSelection)
        {
            _selAnchorRow = newR;
            _selAnchorCol = newC;
        }
        _selEndRow = newR;
        _selEndCol = newC;

        EnsureCellVisible(newR, newC);
        _viewport.InvalidateVisual();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void ClearSelectionContents()
    {
        for (int r = SelMinRow; r <= SelMaxRow; r++)
        {
            for (int c = SelMinCol; c <= SelMaxCol; c++)
            {
                var cell = _worksheet.TryGetCell(r, c);
                if (cell != null)
                {
                    cell.Value = string.Empty;
                    cell.Formula = string.Empty;
                }
            }
        }

        FormulaEvaluator.RecalculateSheet(_worksheet, _workbook);
        _viewport.InvalidateVisual();
        CellCommitted?.Invoke(this, EventArgs.Empty);
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void CopySelectionToClipboard(bool cut)
    {
        var sb = new StringBuilder();
        for (int r = SelMinRow; r <= SelMaxRow; r++)
        {
            for (int c = SelMinCol; c <= SelMaxCol; c++)
            {
                if (c > SelMinCol) sb.Append('\t');
                var cell = _worksheet.TryGetCell(r, c);
                sb.Append(cell?.Value ?? string.Empty);
                if (cut && cell != null)
                {
                    cell.Value = string.Empty;
                    cell.Formula = string.Empty;
                }
            }

            if (r < SelMaxRow) sb.AppendLine();
        }

        try { Clipboard.SetText(sb.ToString()); } catch { }
        if (cut)
        {
            FormulaEvaluator.RecalculateSheet(_worksheet, _workbook);
            _viewport.InvalidateVisual();
            CellCommitted?.Invoke(this, EventArgs.Empty);
        }
    }

    private void PasteFromClipboard()
    {
        string text;
        try { text = Clipboard.GetText(); } catch { return; }
        if (string.IsNullOrEmpty(text)) return;

        string[] lines = text.Replace("\r\n", "\n").Split('\n');
        for (int dr = 0; dr < lines.Length; dr++)
        {
            if (dr == lines.Length - 1 && lines[dr].Length == 0 && lines.Length > 1) break;
            string[] cols = lines[dr].Split('\t');
            for (int dc = 0; dc < cols.Length; dc++)
            {
                int r = _activeRow + dr;
                int c = _activeCol + dc;
                var cell = _worksheet.GetCell(r, c);
                if (cols[dc].StartsWith('=')) cell.Formula = cols[dc];
                else
                {
                    cell.Formula = string.Empty;
                    cell.Value = cols[dc];
                }
                _worksheet.MaxRow = Math.Max(_worksheet.MaxRow, r);
                _worksheet.MaxColumn = Math.Max(_worksheet.MaxColumn, c);
            }
        }

        FormulaEvaluator.RecalculateSheet(_worksheet, _workbook);
        _viewport.InvalidateVisual();
        CellCommitted?.Invoke(this, EventArgs.Empty);
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void ExecuteAutofill(int targetEndRow, int targetEndCol)
    {
        int srcMinR = SelMinRow, srcMaxR = SelMaxRow;
        int srcMinC = SelMinCol, srcMaxC = SelMaxCol;

        if (targetEndRow > srcMaxR)
        {
            for (int c = srcMinC; c <= srcMaxC; c++)
            {
                AutofillVertical(c, srcMinR, srcMaxR, targetEndRow);
            }
        }
        else if (targetEndCol > srcMaxC)
        {
            for (int r = srcMinR; r <= srcMaxR; r++)
            {
                AutofillHorizontal(r, srcMinC, srcMaxC, targetEndCol);
            }
        }

        _selEndRow = Math.Max(srcMaxR, targetEndRow);
        _selEndCol = Math.Max(srcMaxC, targetEndCol);
        _worksheet.MaxRow = Math.Max(_worksheet.MaxRow, _selEndRow);
        _worksheet.MaxColumn = Math.Max(_worksheet.MaxColumn, _selEndCol);
        FormulaEvaluator.RecalculateSheet(_worksheet, _workbook);
        _viewport.InvalidateVisual();
        CellCommitted?.Invoke(this, EventArgs.Empty);
    }

    private void AutofillVertical(int col, int r1, int r2, int destMaxR)
    {
        int count = r2 - r1 + 1;
        var nums = new List<double>();
        for (int r = r1; r <= r2; r++)
        {
            string val = _worksheet.TryGetCell(r, col)?.Value ?? string.Empty;
            if (double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out double d)) nums.Add(d);
        }

        bool isLinear = nums.Count == count && count >= 2;
        double step = isLinear ? nums[1] - nums[0] : (nums.Count == 1 ? 1.0 : 0.0);

        for (int r = r2 + 1; r <= destMaxR; r++)
        {
            int srcRow = r1 + ((r - r1) % count);
            var srcCell = _worksheet.GetCell(srcRow, col);
            var dstCell = _worksheet.GetCell(r, col);

            if (!string.IsNullOrEmpty(srcCell.Formula))
            {
                dstCell.Formula = ShiftFormulaRefs(srcCell.Formula, r - srcRow, 0);
            }
            else if (nums.Count == count)
            {
                double val = isLinear ? nums[count - 1] + step * (r - r2) : nums[0] + (r - r1);
                dstCell.Formula = string.Empty;
                dstCell.Value = val.ToString(CultureInfo.InvariantCulture);
            }
            else
            {
                dstCell.Formula = string.Empty;
                dstCell.Value = srcCell.Value;
            }
        }
    }

    private void AutofillHorizontal(int row, int c1, int c2, int destMaxC)
    {
        int count = c2 - c1 + 1;
        for (int c = c2 + 1; c <= destMaxC; c++)
        {
            int srcCol = c1 + ((c - c1) % count);
            var srcCell = _worksheet.GetCell(row, srcCol);
            var dstCell = _worksheet.GetCell(row, c);
            if (!string.IsNullOrEmpty(srcCell.Formula))
            {
                dstCell.Formula = ShiftFormulaRefs(srcCell.Formula, 0, c - srcCol);
            }
            else
            {
                dstCell.Formula = string.Empty;
                dstCell.Value = srcCell.Value;
            }
        }
    }

    private static string ShiftFormulaRefs(string formula, int dRow, int dCol)
    {
        return Regex.Replace(formula, @"(\$?)([A-Z]{1,3})(\$?)(\d+)", m =>
        {
            bool absC = m.Groups[1].Value == "$";
            string colLetters = m.Groups[2].Value;
            bool absR = m.Groups[3].Value == "$";
            int rowNum = int.Parse(m.Groups[4].Value);
            var (_, colNum) = FormulaEvaluator.ParseCellReference(colLetters + "1");

            int outCol = absC ? colNum : Math.Max(1, colNum + dCol);
            int outRow = absR ? rowNum : Math.Max(1, rowNum + dRow);
            string newColLetters = FormulaEvaluator.ToCellReference(1, outCol).TrimEnd('1');
            return $"{(absC ? "$" : "")}{newColLetters}{(absR ? "$" : "")}{outRow}";
        });
    }

    private Color ParseHex(string? hex, Color fallback)
    {
        if (string.IsNullOrWhiteSpace(hex)) return fallback;
        string clean = hex.Trim().TrimStart('#');
        if (clean.Length != 6 && clean.Length != 8) return fallback;
        if (_colorCache.TryGetValue(clean, out var c)) return c;
        try
        {
            c = (Color)ColorConverter.ConvertFromString("#" + clean);
            _colorCache[clean] = c;
            return c;
        }
        catch { return fallback; }
    }

    private sealed class GridViewport : FrameworkElement
    {
        private readonly SpreadsheetGridControl _owner;

        public GridViewport(SpreadsheetGridControl owner)
        {
            _owner = owner;
            ClipToBounds = true;
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonDown(e);
            _owner.Focus();
            if (_owner._isEditing) _owner.CommitEdit();

            var pt = e.GetPosition(this);
            var cols = _owner.ComputeVisibleColumns(ActualWidth);
            var rows = _owner.ComputeVisibleRows(ActualHeight);

            // Column divider resize hit-test
            if (pt.Y <= ColHeaderHeight)
            {
                foreach (var c in cols)
                {
                    if (Math.Abs(pt.X - (c.Start + c.Size)) <= 4.5)
                    {
                        _owner._resizingCol = c.Index;
                        _owner._resizeStartCoord = pt.X;
                        _owner._resizeStartSize = c.Size / _owner._zoomScale;
                        CaptureMouse();
                        return;
                    }
                }

                // Header click selects column
                var colHit = cols.FirstOrDefault(c => pt.X >= c.Start && pt.X <= c.Start + c.Size);
                if (colHit.Index > 0)
                {
                    _owner._activeRow = 1;
                    _owner._activeCol = colHit.Index;
                    _owner._selAnchorRow = 1;
                    _owner._selEndRow = Math.Max(50, _owner._worksheet.MaxRow);
                    _owner._selAnchorCol = colHit.Index;
                    _owner._selEndCol = colHit.Index;
                    InvalidateVisual();
                    _owner.SelectionChanged?.Invoke(_owner, EventArgs.Empty);
                }

                return;
            }

            // Row divider resize hit-test
            if (pt.X <= RowHeaderWidth)
            {
                foreach (var r in rows)
                {
                    if (Math.Abs(pt.Y - (r.Start + r.Size)) <= 4.0)
                    {
                        _owner._resizingRow = r.Index;
                        _owner._resizeStartCoord = pt.Y;
                        _owner._resizeStartSize = r.Size / _owner._zoomScale;
                        CaptureMouse();
                        return;
                    }
                }

                var rowHit = rows.FirstOrDefault(r => pt.Y >= r.Start && pt.Y <= r.Start + r.Size);
                if (rowHit.Index > 0)
                {
                    _owner._activeRow = rowHit.Index;
                    _owner._activeCol = 1;
                    _owner._selAnchorRow = rowHit.Index;
                    _owner._selEndRow = rowHit.Index;
                    _owner._selAnchorCol = 1;
                    _owner._selEndCol = Math.Max(15, _owner._worksheet.MaxColumn);
                    InvalidateVisual();
                    _owner.SelectionChanged?.Invoke(_owner, EventArgs.Empty);
                }

                return;
            }

            // Fill-handle hit test
            if (IsOverFillHandle(pt, cols, rows))
            {
                _owner._isFillDragging = true;
                _owner._fillTargetEndRow = _owner.SelMaxRow;
                _owner._fillTargetEndCol = _owner.SelMaxCol;
                CaptureMouse();
                return;
            }

            var (hitR, hitC) = HitTestCell(pt, cols, rows);
            if (e.ClickCount >= 2)
            {
                _owner.NavigateTo(hitR, hitC);
                _owner.BeginEdit();
                return;
            }

            if ((Keyboard.Modifiers & ModifierKeys.Shift) != 0)
            {
                _owner._selEndRow = hitR;
                _owner._selEndCol = hitC;
            }
            else
            {
                _owner._activeRow = hitR;
                _owner._activeCol = hitC;
                _owner._selAnchorRow = hitR;
                _owner._selAnchorCol = hitC;
                _owner._selEndRow = hitR;
                _owner._selEndCol = hitC;
            }

            _owner._isDragSelecting = true;
            CaptureMouse();
            InvalidateVisual();
            _owner.SelectionChanged?.Invoke(_owner, EventArgs.Empty);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            var pt = e.GetPosition(this);
            var cols = _owner.ComputeVisibleColumns(ActualWidth);
            var rows = _owner.ComputeVisibleRows(ActualHeight);

            if (_owner._resizingCol > 0)
            {
                double delta = (pt.X - _owner._resizeStartCoord) / _owner._zoomScale;
                double newWidthChars = Math.Max(3.0, (_owner._resizeStartSize + delta) / 8.2);
                _owner._worksheet.ColumnWidths[_owner._resizingCol] = newWidthChars;
                InvalidateVisual();
                return;
            }

            if (_owner._resizingRow > 0)
            {
                double delta = (pt.Y - _owner._resizeStartCoord) / _owner._zoomScale;
                double newHeightPt = Math.Max(12.0, (_owner._resizeStartSize + delta) * 72.0 / 96.0);
                _owner._worksheet.RowHeights[_owner._resizingRow] = newHeightPt;
                InvalidateVisual();
                return;
            }

            if (_owner._isFillDragging)
            {
                var (hr, hc) = HitTestCell(pt, cols, rows);
                _owner._fillTargetEndRow = Math.Max(_owner.SelMaxRow, hr);
                _owner._fillTargetEndCol = Math.Max(_owner.SelMaxCol, hc);
                InvalidateVisual();
                return;
            }

            if (_owner._isDragSelecting)
            {
                var (hr, hc) = HitTestCell(pt, cols, rows);
                if (hr != _owner._selEndRow || hc != _owner._selEndCol)
                {
                    _owner._selEndRow = hr;
                    _owner._selEndCol = hc;
                    InvalidateVisual();
                    _owner.SelectionChanged?.Invoke(_owner, EventArgs.Empty);
                }

                return;
            }

            // Hover cursor feedback
            if (pt.Y <= ColHeaderHeight && cols.Any(c => Math.Abs(pt.X - (c.Start + c.Size)) <= 4.5))
            {
                Cursor = Cursors.SizeWE;
            }
            else if (pt.X <= RowHeaderWidth && rows.Any(r => Math.Abs(pt.Y - (r.Start + r.Size)) <= 4.0))
            {
                Cursor = Cursors.SizeNS;
            }
            else if (IsOverFillHandle(pt, cols, rows))
            {
                Cursor = Cursors.Cross;
            }
            else
            {
                Cursor = Cursors.Arrow;
            }
        }

        protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonUp(e);
            if (_owner._resizingCol > 0 || _owner._resizingRow > 0)
            {
                _owner._resizingCol = -1;
                _owner._resizingRow = -1;
                ReleaseMouseCapture();
                return;
            }

            if (_owner._isFillDragging)
            {
                _owner._isFillDragging = false;
                ReleaseMouseCapture();
                _owner.ExecuteAutofill(_owner._fillTargetEndRow, _owner._fillTargetEndCol);
                return;
            }

            if (_owner._isDragSelecting)
            {
                _owner._isDragSelecting = false;
                ReleaseMouseCapture();
            }
        }

        private bool IsOverFillHandle(Point pt, List<AxisBand> cols, List<AxisBand> rows)
        {
            var cBand = cols.FirstOrDefault(c => c.Index == _owner.SelMaxCol);
            var rBand = rows.FirstOrDefault(r => r.Index == _owner.SelMaxRow);
            if (cBand.Index != _owner.SelMaxCol || rBand.Index != _owner.SelMaxRow) return false;

            double hx = cBand.Start + cBand.Size;
            double hy = rBand.Start + rBand.Size;
            return Math.Abs(pt.X - hx) <= 6 && Math.Abs(pt.Y - hy) <= 6;
        }

        private static (int Row, int Col) HitTestCell(Point pt, List<AxisBand> cols, List<AxisBand> rows)
        {
            int col = cols.FirstOrDefault(c => pt.X >= c.Start && pt.X <= c.Start + c.Size).Index;
            if (col <= 0) col = cols.LastOrDefault().Index;
            int row = rows.FirstOrDefault(r => pt.Y >= r.Start && pt.Y <= r.Start + r.Size).Index;
            if (row <= 0) row = rows.LastOrDefault().Index;
            return (Math.Max(1, row), Math.Max(1, col));
        }

        protected override void OnRender(DrawingContext dc)
        {
            base.OnRender(dc);
            double w = ActualWidth;
            double h = ActualHeight;
            if (w <= 0 || h <= 0) return;

            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, w, h));

            var cols = _owner.ComputeVisibleColumns(w);
            var rows = _owner.ComputeVisibleRows(h);
            var colLookup = cols.ToDictionary(c => c.Index);
            var rowLookup = rows.ToDictionary(r => r.Index);

            double freezeX = RowHeaderWidth + cols.Where(c => c.IsFrozen).Sum(c => c.Size);
            double freezeY = ColHeaderHeight + rows.Where(r => r.IsFrozen).Sum(r => r.Size);

            // Render 4 quadrants properly clipped
            DrawQuadrant(dc, cols.Where(c => !c.IsFrozen).ToList(), rows.Where(r => !r.IsFrozen).ToList(), new Rect(freezeX, freezeY, Math.Max(0, w - freezeX), Math.Max(0, h - freezeY)), colLookup, rowLookup);
            DrawQuadrant(dc, cols.Where(c => c.IsFrozen).ToList(), rows.Where(r => !r.IsFrozen).ToList(), new Rect(RowHeaderWidth, freezeY, Math.Max(0, freezeX - RowHeaderWidth), Math.Max(0, h - freezeY)), colLookup, rowLookup);
            DrawQuadrant(dc, cols.Where(c => !c.IsFrozen).ToList(), rows.Where(r => r.IsFrozen).ToList(), new Rect(freezeX, ColHeaderHeight, Math.Max(0, w - freezeX), Math.Max(0, freezeY - ColHeaderHeight)), colLookup, rowLookup);
            DrawQuadrant(dc, cols.Where(c => c.IsFrozen).ToList(), rows.Where(r => r.IsFrozen).ToList(), new Rect(RowHeaderWidth, ColHeaderHeight, Math.Max(0, freezeX - RowHeaderWidth), Math.Max(0, freezeY - ColHeaderHeight)), colLookup, rowLookup);

            // Spill outlines & active selection
            DrawSpillOutlines(dc, colLookup, rowLookup);
            DrawSelectionBox(dc, colLookup, rowLookup);

            // Floating charts & DrawingML shapes
            DrawShapes(dc, cols, rows, colLookup, rowLookup, w, h);
            DrawCharts(dc, cols, rows);

            // Page Layout / Page Break Preview guides & watermarks
            DrawPageBreakOverlay(dc, cols, rows, w, h);

            // Freeze split divider lines
            if (_owner._worksheet.FreezeRow > 0 || _owner._worksheet.FreezeColumn > 0)
            {
                var freezePen = new Pen(new SolidColorBrush(Color.FromRgb(107, 114, 128)), 1.5);
                if (_owner._worksheet.FreezeRow > 0) dc.DrawLine(freezePen, new Point(0, freezeY), new Point(w, freezeY));
                if (_owner._worksheet.FreezeColumn > 0) dc.DrawLine(freezePen, new Point(freezeX, 0), new Point(freezeX, h));
            }

            // Headers always on top
            DrawHeaders(dc, cols, rows, w, h);
        }

        private enum BorderWeightPass
        {
            Regular,
            Accent
        }

        private void DrawPageBreakOverlay(DrawingContext dc, List<AxisBand> cols, List<AxisBand> rows, double w, double h)
        {
            if (_owner._viewMode == ExcelViewModeKind.Normal) return;

            bool isBreakPreview = _owner._viewMode == ExcelViewModeKind.PageBreakPreview;
            var (paR1, paC1, paR2, paC2) = ResolvePrintBounds();

            var colLookup = cols.ToDictionary(c => c.Index);
            var rowLookup = rows.ToDictionary(r => r.Index);
            int freezeC = Math.Max(0, _owner._worksheet.FreezeColumn);
            int freezeR = Math.Max(0, _owner._worksheet.FreezeRow);

            double paLeft = ResolveColStartX(paC1, colLookup, paC1 <= freezeC);
            double paTop = ResolveRowStartY(paR1, rowLookup, paR1 <= freezeR);
            double paRight = paLeft;
            for (int c = paC1; c <= paC2; c++) paRight += _owner.GetColWidthPx(c);
            double paBottom = paTop;
            for (int r = paR1; r <= paR2; r++) paBottom += _owner.GetRowHeightPx(r);

            var dataRect = new Rect(RowHeaderWidth, ColHeaderHeight, Math.Max(0, w - RowHeaderWidth), Math.Max(0, h - ColHeaderHeight));
            var paRect = new Rect(paLeft, paTop, Math.Max(1, paRight - paLeft), Math.Max(1, paBottom - paTop));

            dc.PushClip(new RectangleGeometry(dataRect));

            if (isBreakPreview)
            {
                ShadeOutsidePrintArea(dc, dataRect, paRect);
            }

            var (colBreakOffsets, rowBreakOffsets) = ComputeBreakOffsets(paR1, paC1, paR2, paC2, paLeft, paTop);

            var lineBrush = isBreakPreview
                ? new SolidColorBrush(Color.FromRgb(29, 78, 216))
                : new SolidColorBrush(Color.FromRgb(148, 163, 184));
            var breakPen = new Pen(lineBrush, isBreakPreview ? 1.6 : 1.1) { DashStyle = DashStyles.Dash };

            dc.PushClip(new RectangleGeometry(paRect));
            foreach (double bx in colBreakOffsets)
            {
                dc.DrawLine(breakPen, new Point(bx, paTop), new Point(bx, paBottom));
            }

            foreach (double by in rowBreakOffsets)
            {
                dc.DrawLine(breakPen, new Point(paLeft, by), new Point(paRight, by));
            }

            if (isBreakPreview)
            {
                DrawPageWatermarks(dc, paRect, colBreakOffsets, rowBreakOffsets);
            }
            dc.Pop();

            if (isBreakPreview)
            {
                var outerPen = new Pen(new SolidColorBrush(Color.FromRgb(30, 58, 138)), 2.0);
                dc.DrawRectangle(null, outerPen, paRect);
            }
            else if (paRight < w)
            {
                var tf = new Typeface(new FontFamily("Yu Gothic UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
                var badgeBrush = new SolidColorBrush(Color.FromRgb(100, 116, 139));
                var lbl = new FormattedText("A4 印刷範囲", CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 10.5, badgeBrush, 1.0);
                dc.DrawText(lbl, new Point(Math.Max(RowHeaderWidth + 4, paRight - lbl.Width - 6), ColHeaderHeight + 4));
            }

            dc.Pop();
        }

        private (int R1, int C1, int R2, int C2) ResolvePrintBounds()
        {
            if (TryParseArea(_owner._worksheet.PrintArea, out int pr1, out int pc1, out int pr2, out int pc2))
            {
                return (pr1, pc1, pr2, pc2);
            }

            int maxR = 1;
            int maxC = 1;
            foreach (var cell in _owner._worksheet.Cells.Values)
            {
                bool hasContent = !string.IsNullOrEmpty(cell.Value) || !string.IsNullOrEmpty(cell.Formula) || cell.Borders.HasAny || !string.IsNullOrEmpty(cell.BackgroundColorHex);
                if (!hasContent) continue;
                if (cell.Row > maxR) maxR = cell.Row;
                if (cell.Column > maxC) maxC = cell.Column;
            }

            foreach (var shp in _owner._worksheet.Shapes)
            {
                if (shp.ToRow > maxR) maxR = shp.ToRow;
                if (shp.ToCol > maxC) maxC = shp.ToCol;
            }

            return (1, 1, Math.Max(12, maxR), Math.Max(8, maxC));
        }

        private static bool TryParseArea(string? rangeText, out int r1, out int c1, out int r2, out int c2)
        {
            r1 = c1 = r2 = c2 = 0;
            if (string.IsNullOrWhiteSpace(rangeText)) return false;

            int bang = rangeText.LastIndexOf('!');
            string raw = (bang >= 0 ? rangeText[(bang + 1)..] : rangeText).Replace("$", "").Trim();
            string[] parts = raw.Split(':');
            if (parts.Length == 0 || string.IsNullOrWhiteSpace(parts[0])) return false;

            var (sr, sc) = FormulaEvaluator.ParseCellReference(parts[0]);
            if (sr <= 0 || sc <= 0) return false;

            int er = sr;
            int ec = sc;
            if (parts.Length >= 2)
            {
                var (pr, pc) = FormulaEvaluator.ParseCellReference(parts[1]);
                if (pr > 0 && pc > 0)
                {
                    er = pr;
                    ec = pc;
                }
            }

            r1 = Math.Min(sr, er);
            c1 = Math.Min(sc, ec);
            r2 = Math.Max(sr, er);
            c2 = Math.Max(sc, ec);
            return true;
        }

        private static void ShadeOutsidePrintArea(DrawingContext dc, Rect dataRect, Rect paRect)
        {
            var shade = new SolidColorBrush(Color.FromArgb(148, 128, 128, 128));
            if (paRect.Top > dataRect.Top)
            {
                dc.DrawRectangle(shade, null, new Rect(dataRect.Left, dataRect.Top, dataRect.Width, Math.Min(dataRect.Bottom, paRect.Top) - dataRect.Top));
            }

            if (paRect.Bottom < dataRect.Bottom)
            {
                double top = Math.Max(dataRect.Top, paRect.Bottom);
                dc.DrawRectangle(shade, null, new Rect(dataRect.Left, top, dataRect.Width, dataRect.Bottom - top));
            }

            double midTop = Math.Max(dataRect.Top, paRect.Top);
            double midBot = Math.Min(dataRect.Bottom, paRect.Bottom);
            if (midBot <= midTop) return;

            if (paRect.Left > dataRect.Left)
            {
                dc.DrawRectangle(shade, null, new Rect(dataRect.Left, midTop, Math.Min(dataRect.Right, paRect.Left) - dataRect.Left, midBot - midTop));
            }

            if (paRect.Right < dataRect.Right)
            {
                double left = Math.Max(dataRect.Left, paRect.Right);
                dc.DrawRectangle(shade, null, new Rect(left, midTop, dataRect.Right - left, midBot - midTop));
            }
        }

        private (List<double> ColX, List<double> RowY) ComputeBreakOffsets(
            int paR1,
            int paC1,
            int paR2,
            int paC2,
            double paLeft,
            double paTop)
        {
            double scale = Math.Clamp(_owner._worksheet.PageScalePercent / 100.0, 0.1, 4.0);
            double pageW = (_owner._worksheet.IsLandscape ? 1120.0 : 810.0) / scale * _owner._zoomScale;
            double pageH = (_owner._worksheet.IsLandscape ? 790.0 : 1120.0) / scale * _owner._zoomScale;

            var manualCols = new HashSet<int>(_owner._worksheet.ManualColBreaks);
            var manualRows = new HashSet<int>(_owner._worksheet.ManualRowBreaks);

            var colBreaks = new List<double>();
            double accW = 0;
            double curX = paLeft;
            for (int c = paC1; c < paC2; c++)
            {
                double cw = _owner.GetColWidthPx(c);
                curX += cw;
                accW += cw;

                bool isManual = manualCols.Contains(c);
                bool nextExceeds = !isManual && (accW + _owner.GetColWidthPx(c + 1) > pageW * 1.06 && accW > 80);
                if (isManual || nextExceeds)
                {
                    colBreaks.Add(curX);
                    accW = 0;
                }
            }

            var rowBreaks = new List<double>();
            double accH = 0;
            double curY = paTop;
            for (int r = paR1; r < paR2; r++)
            {
                double rh = _owner.GetRowHeightPx(r);
                curY += rh;
                accH += rh;

                bool isManual = manualRows.Contains(r);
                bool nextExceeds = !isManual && (accH + _owner.GetRowHeightPx(r + 1) > pageH * 1.02 && accH > 120);
                if (isManual || nextExceeds)
                {
                    rowBreaks.Add(curY);
                    accH = 0;
                }
            }

            return (colBreaks, rowBreaks);
        }

        private static void DrawPageWatermarks(DrawingContext dc, Rect paRect, List<double> colBreaks, List<double> rowBreaks)
        {
            var xs = new List<double> { paRect.Left };
            xs.AddRange(colBreaks);
            xs.Add(paRect.Right);

            var ys = new List<double> { paRect.Top };
            ys.AddRange(rowBreaks);
            ys.Add(paRect.Bottom);

            var tf = new Typeface(new FontFamily("Yu Gothic UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
            var wmBrush = new SolidColorBrush(Color.FromArgb(26, 30, 58, 138));
            int pageNo = 1;

            for (int c = 0; c < xs.Count - 1; c++)
            {
                for (int r = 0; r < ys.Count - 1; r++)
                {
                    double cw = xs[c + 1] - xs[c];
                    double ch = ys[r + 1] - ys[r];
                    if (cw >= 140 && ch >= 120)
                    {
                        var txt = new FormattedText($"ページ {pageNo}", CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 34, wmBrush, 1.0);
                        dc.DrawText(txt, new Point(xs[c] + (cw - txt.Width) / 2.0, ys[r] + (ch - txt.Height) / 2.0));
                    }

                    pageNo++;
                }
            }
        }

        private Dictionary<(int Row, int Col), (int R1, int C1, int R2, int C2)> BuildMergeCellMap()
        {
            var map = new Dictionary<(int Row, int Col), (int R1, int C1, int R2, int C2)>();
            foreach (string merge in _owner._worksheet.MergedRanges)
            {
                if (!TryParseArea(merge, out int r1, out int c1, out int r2, out int c2)) continue;

                for (int r = r1; r <= r2; r++)
                {
                    for (int c = c1; c <= c2; c++)
                    {
                        map[(r, c)] = (r1, c1, r2, c2);
                    }
                }
            }

            return map;
        }

        private void DrawQuadrant(
            DrawingContext dc,
            List<AxisBand> qCols,
            List<AxisBand> qRows,
            Rect clipRect,
            Dictionary<int, AxisBand> colLookup,
            Dictionary<int, AxisBand> rowLookup)
        {
            if (qCols.Count == 0 || qRows.Count == 0 || clipRect.Width <= 0 || clipRect.Height <= 0) return;

            dc.PushClip(new RectangleGeometry(clipRect));

            if (_owner._worksheet.ShowGridLines)
            {
                var gridPen = new Pen(new SolidColorBrush(Color.FromRgb(226, 232, 240)), 0.75);
                foreach (var c in qCols)
                {
                    double rx = c.Start + c.Size;
                    dc.DrawLine(gridPen, new Point(rx, clipRect.Top), new Point(rx, clipRect.Bottom));
                }

                foreach (var r in qRows)
                {
                    double by = r.Start + r.Size;
                    dc.DrawLine(gridPen, new Point(clipRect.Left, by), new Point(clipRect.Right, by));
                }
            }

            int minVisC = qCols[0].Index;
            int maxVisC = qCols[^1].Index;
            int minVisR = qRows[0].Index;
            int maxVisR = qRows[^1].Index;
            bool isFrozenCols = qCols[0].IsFrozen;
            bool isFrozenRows = qRows[0].IsFrozen;

            var visibleMerges = CollectVisibleMerges(minVisR, maxVisR, minVisC, maxVisC, colLookup, rowLookup, isFrozenCols, isFrozenRows);
            var mergeMap = BuildMergeCellMap();

            // Pass 1: Background fills, conditional formatting & DataBars
            foreach (var r in qRows)
            {
                foreach (var c in qCols)
                {
                    var cell = _owner._worksheet.TryGetCell(r.Index, c.Index);
                    if (cell == null || cell.IsMergedOrigin || cell.IsMergedChild) continue;
                    DrawCellBackground(dc, cell, new Rect(c.Start, r.Start, c.Size, r.Size));
                }
            }

            foreach (var (origin, mRect) in visibleMerges)
            {
                DrawCellBackground(dc, origin, mRect, forceOpaque: true);
            }

            // Pass 2a: Regular thin/dashed/dotted borders (suppressing interior edges of merged ranges)
            foreach (var r in qRows)
            {
                foreach (var c in qCols)
                {
                    var cell = _owner._worksheet.TryGetCell(r.Index, c.Index);
                    if (cell == null) continue;
                    DrawCellBorders(dc, cell, new Rect(c.Start, r.Start, c.Size, r.Size), mergeMap, BorderWeightPass.Regular);
                }
            }

            // Pass 2b: Accent borders (Medium/Double/Thick) so colored frames always draw over thin black lines
            foreach (var r in qRows)
            {
                foreach (var c in qCols)
                {
                    var cell = _owner._worksheet.TryGetCell(r.Index, c.Index);
                    if (cell == null) continue;
                    DrawCellBorders(dc, cell, new Rect(c.Start, r.Start, c.Size, r.Size), mergeMap, BorderWeightPass.Accent);
                }
            }

            foreach (var (origin, mRect) in visibleMerges)
            {
                DrawMergedPerimeterFallback(dc, origin, mRect, mergeMap);
            }

            // Pass 3: Cell text (including horizontal overflow across empty neighbor cells) & comment markers
            foreach (var (origin, mRect) in visibleMerges)
            {
                DrawCellText(dc, origin, mRect, mRect);
                DrawCommentMarker(dc, origin, mRect);
            }

            int scanStartCol = isFrozenCols ? minVisC : Math.Max(_owner._worksheet.FreezeColumn + 1, minVisC - 32);
            int scanEndCol = isFrozenCols ? maxVisC : maxVisC + 32;

            foreach (var r in qRows)
            {
                foreach (var c in qCols)
                {
                    var cell = _owner._worksheet.TryGetCell(r.Index, c.Index);
                    if (cell != null && !cell.IsMergedOrigin && !cell.IsMergedChild)
                    {
                        DrawCommentMarker(dc, cell, new Rect(c.Start, r.Start, c.Size, r.Size));
                    }
                }

                for (int colIdx = scanStartCol; colIdx <= scanEndCol; colIdx++)
                {
                    if (_owner._worksheet.HiddenColumns.Contains(colIdx)) continue;

                    var cell = _owner._worksheet.TryGetCell(r.Index, colIdx);
                    if (cell == null || cell.IsMergedOrigin || cell.IsMergedChild) continue;

                    string display = CellFormatter.FormatValue(cell.Value, cell.NumberFormat);
                    if (string.IsNullOrEmpty(display)) continue;

                    double cellX = colLookup.TryGetValue(colIdx, out var band)
                        ? band.Start
                        : ResolveColStartX(colIdx, colLookup, isFrozenCols);
                    double cellW = band.Index == colIdx ? band.Size : _owner.GetColWidthPx(colIdx);
                    var cellRect = new Rect(cellX, r.Start, cellW, r.Size);
                    Rect overflowClip = ComputeOverflowClipRect(r.Index, colIdx, cellRect, cell, clipRect, colLookup, scanEndCol, isFrozenCols);

                    if (overflowClip.Width > 0.5 && overflowClip.Right >= clipRect.Left && overflowClip.Left <= clipRect.Right)
                    {
                        DrawCellText(dc, cell, cellRect, overflowClip);
                    }
                }
            }

            dc.Pop();
        }

        private List<(SpreadsheetCellModel Origin, Rect Bounds)> CollectVisibleMerges(
            int minR,
            int maxR,
            int minC,
            int maxC,
            Dictionary<int, AxisBand> colLookup,
            Dictionary<int, AxisBand> rowLookup,
            bool isFrozenCols,
            bool isFrozenRows)
        {
            var list = new List<(SpreadsheetCellModel, Rect)>();
            var seen = new HashSet<(int, int)>();

            foreach (string merge in _owner._worksheet.MergedRanges)
            {
                string[] parts = merge.Split(':');
                if (parts.Length != 2) continue;

                var (r1, c1) = FormulaEvaluator.ParseCellReference(parts[0]);
                var (r2, c2) = FormulaEvaluator.ParseCellReference(parts[1]);
                if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) continue;
                if (!seen.Add((r1, c1))) continue;

                double x1 = ResolveColStartX(c1, colLookup, isFrozenCols);
                double y1 = ResolveRowStartY(r1, rowLookup, isFrozenRows);
                double w = 0;
                for (int c = c1; c <= c2; c++) w += _owner.GetColWidthPx(c);
                double h = 0;
                for (int r = r1; r <= r2; r++) h += _owner.GetRowHeightPx(r);

                if (w > 0 && h > 0)
                {
                    list.Add((_owner._worksheet.GetCell(r1, c1), new Rect(x1, y1, w, h)));
                }
            }

            return list;
        }

        private double ResolveColStartX(int targetCol, Dictionary<int, AxisBand> colLookup, bool isFrozen)
        {
            if (colLookup.TryGetValue(targetCol, out var b)) return b.Start;

            if (isFrozen)
            {
                double fx = RowHeaderWidth;
                for (int c = 1; c < targetCol; c++) fx += _owner.GetColWidthPx(c);
                return fx;
            }

            int freezeC = Math.Max(0, _owner._worksheet.FreezeColumn);
            double scrollOriginX = RowHeaderWidth;
            for (int c = 1; c <= freezeC; c++) scrollOriginX += _owner.GetColWidthPx(c);

            int firstScroll = Math.Max(freezeC + 1, _owner._scrollCol);
            if (targetCol < firstScroll)
            {
                double x = scrollOriginX;
                for (int c = firstScroll - 1; c >= targetCol; c--) x -= _owner.GetColWidthPx(c);
                return x;
            }

            double px = scrollOriginX;
            for (int c = firstScroll; c < targetCol; c++) px += _owner.GetColWidthPx(c);
            return px;
        }

        private double ResolveRowStartY(int targetRow, Dictionary<int, AxisBand> rowLookup, bool isFrozen)
        {
            if (rowLookup.TryGetValue(targetRow, out var b)) return b.Start;

            if (isFrozen)
            {
                double fy = ColHeaderHeight;
                for (int r = 1; r < targetRow; r++) fy += _owner.GetRowHeightPx(r);
                return fy;
            }

            int freezeR = Math.Max(0, _owner._worksheet.FreezeRow);
            double scrollOriginY = ColHeaderHeight;
            for (int r = 1; r <= freezeR; r++) scrollOriginY += _owner.GetRowHeightPx(r);

            int firstScroll = Math.Max(freezeR + 1, _owner._scrollRow);
            if (targetRow < firstScroll)
            {
                double y = scrollOriginY;
                for (int r = firstScroll - 1; r >= targetRow; r--) y -= _owner.GetRowHeightPx(r);
                return y;
            }

            double py = scrollOriginY;
            for (int r = firstScroll; r < targetRow; r++) py += _owner.GetRowHeightPx(r);
            return py;
        }

        private Rect ComputeOverflowClipRect(
            int rowIdx,
            int colIdx,
            Rect cellRect,
            SpreadsheetCellModel cell,
            Rect quadrantClip,
            Dictionary<int, AxisBand> colLookup,
            int maxScanCol,
            bool isFrozenCols)
        {
            if (cell.WrapText) return cellRect;

            double left = cellRect.Left;
            double right = cellRect.Right;
            bool expandLeft = cell.Alignment is TextAlignmentKind.Right or TextAlignmentKind.Center;
            bool expandRight = cell.Alignment is TextAlignmentKind.Left or TextAlignmentKind.Center or TextAlignmentKind.Justify;

            if (expandRight)
            {
                for (int nc = colIdx + 1; nc <= maxScanCol && right < quadrantClip.Right; nc++)
                {
                    if (_owner._worksheet.HiddenColumns.Contains(nc)) continue;
                    if (IsOverflowBlocked(_owner._worksheet, rowIdx, nc)) break;
                    right += colLookup.TryGetValue(nc, out var b) ? b.Size : _owner.GetColWidthPx(nc);
                }
            }

            if (expandLeft)
            {
                int minBoundCol = isFrozenCols ? 1 : Math.Max(_owner._worksheet.FreezeColumn + 1, 1);
                for (int pc = colIdx - 1; pc >= minBoundCol && left > quadrantClip.Left; pc--)
                {
                    if (_owner._worksheet.HiddenColumns.Contains(pc)) continue;
                    if (IsOverflowBlocked(_owner._worksheet, rowIdx, pc)) break;
                    left -= colLookup.TryGetValue(pc, out var b) ? b.Size : _owner.GetColWidthPx(pc);
                }
            }

            return new Rect(left, cellRect.Top, Math.Max(0, right - left), cellRect.Height);
        }

        private static bool IsOverflowBlocked(SpreadsheetWorksheetModel ws, int row, int col)
        {
            SpreadsheetCellModel? adj = ws.TryGetCell(row, col);
            if (adj == null) return false;
            if (!string.IsNullOrEmpty(adj.Value) || !string.IsNullOrEmpty(adj.Formula)) return true;
            if (adj.IsMergedOrigin || adj.IsMergedChild) return true;
            return !string.IsNullOrEmpty(adj.BackgroundColorHex) &&
                   !adj.BackgroundColorHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase);
        }

        private (string BgHex, string FgHex, double? DataBarRatio, Color DataBarColor) ResolveCellThemeColors(SpreadsheetCellModel cell)
        {
            string bgHex = cell.BackgroundColorHex;
            string fgHex = !string.IsNullOrEmpty(cell.TextColorHex) ? cell.TextColorHex : (!string.IsNullOrEmpty(cell.HyperlinkUrl) ? "0563C1" : "111827");
            double? numVal = double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double nv) ? nv : null;
            double? dataBarRatio = null;
            Color dataBarColor = Color.FromRgb(99, 142, 198);

            foreach (var cf in _owner._worksheet.ConditionalFormattingRules)
            {
                if (cf.ColumnIndex > 0 && cf.ColumnIndex != cell.Column) continue;
                if (!numVal.HasValue) continue;

                bool hit = cf.RuleKind switch
                {
                    ConditionalFormattingRuleKind.GreaterThan => numVal.Value > cf.Value1,
                    ConditionalFormattingRuleKind.LessThan => numVal.Value < cf.Value1,
                    ConditionalFormattingRuleKind.Equal => Math.Abs(numVal.Value - cf.Value1) < 1e-9,
                    ConditionalFormattingRuleKind.Between => numVal.Value >= cf.Value1 && numVal.Value <= cf.Value2,
                    _ => false
                };

                if (hit)
                {
                    bgHex = cf.FillColorHex;
                    fgHex = cf.TextColorHex;
                }
                else if (cf.RuleKind == ConditionalFormattingRuleKind.DataBar)
                {
                    double max = Math.Max(1.0, cf.Value1 > 0 ? cf.Value1 : 100.0);
                    dataBarRatio = Math.Clamp(numVal.Value / max, 0, 1);
                    dataBarColor = _owner.ParseHex(cf.FillColorHex, dataBarColor);
                }
                else if (cf.RuleKind == ConditionalFormattingRuleKind.ColorScale)
                {
                    double max = Math.Max(1.0, cf.Value1 > 0 ? cf.Value1 : 100.0);
                    double ratio = Math.Clamp(numVal.Value / max, 0.0, 1.0);
                    bgHex = ratio >= 0.66 ? "C6EFCE" : (ratio >= 0.33 ? "FFEB9C" : "FFC7CE");
                }
            }

            return (bgHex, fgHex, dataBarRatio, dataBarColor);
        }

        private void DrawCellBackground(DrawingContext dc, SpreadsheetCellModel cell, Rect rect, bool forceOpaque = false)
        {
            var (bgHex, _, dataBarRatio, dataBarColor) = ResolveCellThemeColors(cell);

            if (forceOpaque || (!string.IsNullOrEmpty(bgHex) && !bgHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase)))
            {
                Color bg = string.IsNullOrEmpty(bgHex) ? Colors.White : _owner.ParseHex(bgHex, Colors.White);
                dc.DrawRectangle(new SolidColorBrush(bg), null, rect);
            }

            if (dataBarRatio.HasValue && dataBarRatio.Value > 0)
            {
                var barRect = new Rect(rect.X + 2, rect.Y + 2, Math.Max(2, (rect.Width - 4) * dataBarRatio.Value), Math.Max(2, rect.Height - 4));
                dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(140, dataBarColor.R, dataBarColor.G, dataBarColor.B)), null, barRect);
            }
        }

        private static bool IsAccentBorder(CellBorderStyleKind style) =>
            style is CellBorderStyleKind.Medium or CellBorderStyleKind.Thick or CellBorderStyleKind.Double;

        private static bool MatchesPass(CellBorderStyleKind style, BorderWeightPass pass)
        {
            if (style == CellBorderStyleKind.None) return false;
            return pass == BorderWeightPass.Accent ? IsAccentBorder(style) : !IsAccentBorder(style);
        }

        private void DrawCellBorders(
            DrawingContext dc,
            SpreadsheetCellModel cell,
            Rect rect,
            Dictionary<(int Row, int Col), (int R1, int C1, int R2, int C2)> mergeMap,
            BorderWeightPass pass)
        {
            bool inMerge = mergeMap.TryGetValue((cell.Row, cell.Column), out var mb);
            bool drawLeft = !inMerge || cell.Column == mb.C1;
            bool drawRight = !inMerge || cell.Column == mb.C2;
            bool drawTop = !inMerge || cell.Row == mb.R1;
            bool drawBottom = !inMerge || cell.Row == mb.R2;

            var borders = cell.Borders;
            if (!borders.HasAny && !string.IsNullOrEmpty(cell.BorderStyle))
            {
                if (pass != BorderWeightPass.Regular) return;
                var side = new CellBorderSideModel { Style = CellBorderStyleKind.Thin, ColorHex = "000000" };
                if (drawLeft) DrawCellSide(dc, side, rect.TopLeft, rect.BottomLeft);
                if (drawRight) DrawCellSide(dc, side, rect.TopRight, rect.BottomRight);
                if (drawTop) DrawCellSide(dc, side, rect.TopLeft, rect.TopRight);
                if (drawBottom) DrawCellSide(dc, side, rect.BottomLeft, rect.BottomRight);
                return;
            }

            if (!borders.HasAny) return;

            if (drawLeft && MatchesPass(borders.Left.Style, pass)) DrawCellSide(dc, borders.Left, rect.TopLeft, rect.BottomLeft);
            if (drawRight && MatchesPass(borders.Right.Style, pass)) DrawCellSide(dc, borders.Right, rect.TopRight, rect.BottomRight);
            if (drawTop && MatchesPass(borders.Top.Style, pass)) DrawCellSide(dc, borders.Top, rect.TopLeft, rect.TopRight);
            if (drawBottom && MatchesPass(borders.Bottom.Style, pass)) DrawCellSide(dc, borders.Bottom, rect.BottomLeft, rect.BottomRight);
        }

        private void DrawCommentMarker(DrawingContext dc, SpreadsheetCellModel cell, Rect rect)
        {
            if (!string.IsNullOrWhiteSpace(_owner._worksheet.AutoFilterRange) &&
                TryParseArea(_owner._worksheet.AutoFilterRange, out int fr1, out int fc1, out _, out int fc2) &&
                cell.Row == fr1 && cell.Column >= fc1 && cell.Column <= fc2 && rect.Width >= 22)
            {
                var box = new Rect(rect.Right - 15, rect.Bottom - 15, 13, 13);
                dc.DrawRectangle(new SolidColorBrush(Color.FromRgb(241, 245, 249)), new Pen(new SolidColorBrush(Color.FromRgb(148, 163, 184)), 0.8), box);
                var arrow = new StreamGeometry();
                using (var ag = arrow.Open())
                {
                    ag.BeginFigure(new Point(box.X + 3, box.Y + 4.5), true, true);
                    ag.LineTo(new Point(box.Right - 3, box.Y + 4.5), true, false);
                    ag.LineTo(new Point(box.X + box.Width / 2, box.Bottom - 3.5), true, false);
                }
                arrow.Freeze();
                dc.DrawGeometry(new SolidColorBrush(Color.FromRgb(51, 65, 85)), null, arrow);
            }

            if (string.IsNullOrEmpty(cell.Comment)) return;

            var tri = new StreamGeometry();
            using (var g = tri.Open())
            {
                g.BeginFigure(new Point(rect.Right - 6, rect.Top), true, true);
                g.LineTo(new Point(rect.Right, rect.Top), true, false);
                g.LineTo(new Point(rect.Right, rect.Top + 6), true, false);
            }
            tri.Freeze();
            dc.DrawGeometry(Brushes.Red, null, tri);
        }

        private void DrawMergedPerimeterFallback(
            DrawingContext dc,
            SpreadsheetCellModel origin,
            Rect mRect,
            Dictionary<(int Row, int Col), (int R1, int C1, int R2, int C2)> mergeMap)
        {
            if (origin.IsMergedChild || !mergeMap.TryGetValue((origin.Row, origin.Column), out var mb)) return;
            if (!origin.Borders.HasAny && string.IsNullOrEmpty(origin.BorderStyle)) return;

            var edgeCell = _owner._worksheet.TryGetCell(mb.R2, mb.C2);
            bool edgeHasOwnBorders = edgeCell != null && (edgeCell.Borders.HasAny || !string.IsNullOrEmpty(edgeCell.BorderStyle));
            if (edgeHasOwnBorders) return;

            if (origin.Borders.Right.Style != CellBorderStyleKind.None) DrawCellSide(dc, origin.Borders.Right, mRect.TopRight, mRect.BottomRight);
            if (origin.Borders.Bottom.Style != CellBorderStyleKind.None) DrawCellSide(dc, origin.Borders.Bottom, mRect.BottomLeft, mRect.BottomRight);
        }

        private void DrawCellText(DrawingContext dc, SpreadsheetCellModel cell, Rect anchorRect, Rect clipRect)
        {
            string display = _owner._showFormulas && !string.IsNullOrEmpty(cell.Formula)
                ? cell.Formula
                : CellFormatter.FormatValue(cell.Value, cell.NumberFormat);
            if (string.IsNullOrEmpty(display)) return;

            var (_, fgHex, _, _) = ResolveCellThemeColors(cell);
            var brush = new SolidColorBrush(_owner.ParseHex(fgHex, Colors.Black));
            var tf = new Typeface(
                new FontFamily(string.IsNullOrWhiteSpace(cell.FontFamily) ? "Yu Gothic UI" : cell.FontFamily),
                cell.IsItalic ? FontStyles.Italic : FontStyles.Normal,
                cell.IsBold ? FontWeights.Bold : FontWeights.Normal,
                FontStretches.Normal);
            double pxSize = Math.Max(7, cell.FontSizePt * (96.0 / 72.0) * _owner._zoomScale);
            var ft = new FormattedText(display, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, pxSize, brush, 1.0);
            if (cell.WrapText) ft.MaxTextWidth = Math.Max(8, anchorRect.Width - 6);

            double tx = cell.Alignment switch
            {
                TextAlignmentKind.Center => anchorRect.X + (anchorRect.Width - ft.Width) / 2.0,
                TextAlignmentKind.Right => anchorRect.Right - ft.Width - 3.0,
                _ => anchorRect.X + 3.0
            };
            double ty = cell.VerticalAlignment switch
            {
                VerticalAlignmentKind.Top => anchorRect.Y + 1.5,
                VerticalAlignmentKind.Bottom => anchorRect.Bottom - ft.Height - 1.5,
                _ => anchorRect.Y + (anchorRect.Height - ft.Height) / 2.0
            };

            dc.PushClip(new RectangleGeometry(clipRect));
            dc.DrawText(ft, new Point(tx, ty));
            if (cell.IsUnderline || !string.IsNullOrEmpty(cell.HyperlinkUrl))
            {
                dc.DrawLine(new Pen(brush, 0.9), new Point(tx, ty + ft.Height - 1), new Point(tx + ft.Width, ty + ft.Height - 1));
            }

            if (cell.IsStrikeThrough)
            {
                dc.DrawLine(new Pen(brush, 0.9), new Point(tx, ty + ft.Height * 0.5), new Point(tx + ft.Width, ty + ft.Height * 0.5));
            }

            dc.Pop();
        }

        private void DrawShapes(
            DrawingContext dc,
            List<AxisBand> cols,
            List<AxisBand> rows,
            Dictionary<int, AxisBand> colLookup,
            Dictionary<int, AxisBand> rowLookup,
            double w,
            double h)
        {
            if (_owner._worksheet.Shapes.Count == 0 || cols.Count == 0 || rows.Count == 0) return;

            const double EmuPerPx = 9525.0;
            dc.PushClip(new RectangleGeometry(new Rect(RowHeaderWidth, ColHeaderHeight, Math.Max(0, w - RowHeaderWidth), Math.Max(0, h - ColHeaderHeight))));

            foreach (SpreadsheetShapeModel shp in _owner._worksheet.Shapes)
            {
                double x1 = ResolveColStartX(shp.FromCol, colLookup, shp.FromCol <= _owner._worksheet.FreezeColumn) + (shp.FromColOffsetEmu / EmuPerPx) * _owner._zoomScale;
                double y1 = ResolveRowStartY(shp.FromRow, rowLookup, shp.FromRow <= _owner._worksheet.FreezeRow) + (shp.FromRowOffsetEmu / EmuPerPx) * _owner._zoomScale;
                double x2 = ResolveColStartX(shp.ToCol, colLookup, shp.ToCol <= _owner._worksheet.FreezeColumn) + (shp.ToColOffsetEmu / EmuPerPx) * _owner._zoomScale;
                double y2 = ResolveRowStartY(shp.ToRow, rowLookup, shp.ToRow <= _owner._worksheet.FreezeRow) + (shp.ToRowOffsetEmu / EmuPerPx) * _owner._zoomScale;

                double baseW = Math.Max(4, x2 - x1);
                double baseH = Math.Max(4, y2 - y1);
                var rect = new Rect(
                    x1 + shp.RelX * baseW,
                    y1 + shp.RelY * baseH,
                    Math.Max(4, shp.RelW * baseW),
                    Math.Max(4, shp.RelH * baseH));

                if (rect.Right < RowHeaderWidth || rect.Bottom < ColHeaderHeight || rect.Left > w || rect.Top > h)
                {
                    continue;
                }

                if (shp.ImageData != null && shp.ImageData.Length > 0)
                {
                    try
                    {
                        var bi = new BitmapImage();
                        bi.BeginInit();
                        bi.StreamSource = new MemoryStream(shp.ImageData);
                        bi.CacheOption = BitmapCacheOption.OnLoad;
                        bi.EndInit();
                        bi.Freeze();
                        dc.DrawImage(bi, rect);
                    }
                    catch { }
                    continue;
                }

                Brush? fill = shp.HasFill ? new SolidColorBrush(_owner.ParseHex(shp.FillColorHex, Colors.White)) : null;
                Pen? pen = shp.HasOutline ? new Pen(new SolidColorBrush(_owner.ParseHex(shp.OutlineColorHex, Colors.Black)), Math.Max(0.8, shp.OutlineWidthPt * _owner._zoomScale)) : null;

                if (shp.PresetGeometry.Equals("ellipse", StringComparison.OrdinalIgnoreCase))
                {
                    dc.DrawEllipse(fill, pen, new Point(rect.X + rect.Width / 2.0, rect.Y + rect.Height / 2.0), rect.Width / 2.0, rect.Height / 2.0);
                }
                else if (shp.PresetGeometry.Equals("roundRect", StringComparison.OrdinalIgnoreCase))
                {
                    dc.DrawRoundedRectangle(fill, pen, rect, 6, 6);
                }
                else
                {
                    dc.DrawRectangle(fill, pen, rect);
                }

                if (!string.IsNullOrEmpty(shp.Text))
                {
                    var tf = new Typeface(
                        new FontFamily(string.IsNullOrWhiteSpace(shp.FontFamily) ? "Yu Gothic UI" : shp.FontFamily),
                        shp.IsItalic ? FontStyles.Italic : FontStyles.Normal,
                        shp.IsBold ? FontWeights.Bold : FontWeights.Normal,
                        FontStretches.Normal);
                    var ft = new FormattedText(shp.Text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, Math.Max(8, shp.FontSizePt * (96.0 / 72.0) * _owner._zoomScale), new SolidColorBrush(_owner.ParseHex(shp.TextColorHex, Colors.Black)), 1.0);
                    ft.MaxTextWidth = Math.Max(10, rect.Width - 6);
                    double stx = shp.TextAlignment switch
                    {
                        TextAlignmentKind.Left => rect.X + 4.0,
                        TextAlignmentKind.Right => rect.Right - ft.Width - 4.0,
                        _ => rect.X + Math.Max(2, (rect.Width - ft.Width) / 2.0)
                    };
                    dc.DrawText(ft, new Point(stx, rect.Y + Math.Max(2, (rect.Height - ft.Height) / 2.0)));
                }
            }

            dc.Pop();
        }

        private void DrawCellSide(DrawingContext dc, CellBorderSideModel side, Point p1, Point p2)
        {
            if (side.Style == CellBorderStyleKind.None) return;

            var brush = new SolidColorBrush(_owner.ParseHex(side.ColorHex, Colors.Black));
            if (side.Style == CellBorderStyleKind.Double)
            {
                var thinPen = new Pen(brush, 0.85);
                bool vertical = Math.Abs(p1.X - p2.X) < 0.5;
                if (vertical)
                {
                    dc.DrawLine(thinPen, new Point(p1.X - 1.0, p1.Y), new Point(p2.X - 1.0, p2.Y));
                    dc.DrawLine(thinPen, new Point(p1.X + 1.0, p1.Y), new Point(p2.X + 1.0, p2.Y));
                }
                else
                {
                    dc.DrawLine(thinPen, new Point(p1.X, p1.Y - 1.0), new Point(p2.X, p2.Y - 1.0));
                    dc.DrawLine(thinPen, new Point(p1.X, p1.Y + 1.0), new Point(p2.X, p2.Y + 1.0));
                }
                return;
            }

            double thick = side.Style switch
            {
                CellBorderStyleKind.Medium => 2.0,
                CellBorderStyleKind.Thick => 3.0,
                _ => 1.0
            };
            var pen = new Pen(brush, thick);
            if (side.Style == CellBorderStyleKind.Dashed) pen.DashStyle = DashStyles.Dash;
            else if (side.Style == CellBorderStyleKind.Dotted) pen.DashStyle = DashStyles.Dot;
            dc.DrawLine(pen, p1, p2);
        }

        private void DrawSpillOutlines(DrawingContext dc, Dictionary<int, AxisBand> colLookup, Dictionary<int, AxisBand> rowLookup)
        {
            var pen = new Pen(new SolidColorBrush(Color.FromRgb(59, 130, 246)), 1.4) { DashStyle = DashStyles.Dot };
            foreach (var kv in _owner._worksheet.SpillRanges)
            {
                string[] parts = kv.Key.Split(':');
                if (parts.Length != 2 || !int.TryParse(parts[0], out int r1) || !int.TryParse(parts[1], out int c1)) continue;
                var (r2, c2) = kv.Value;
                if (!colLookup.TryGetValue(c1, out var cb1) || !rowLookup.TryGetValue(r1, out var rb1)) continue;
                double endX = colLookup.TryGetValue(c2, out var cb2) ? cb2.Start + cb2.Size : cb1.Start + cb1.Size;
                double endY = rowLookup.TryGetValue(r2, out var rb2) ? rb2.Start + rb2.Size : rb1.Start + rb1.Size;
                dc.DrawRectangle(null, pen, new Rect(cb1.Start, rb1.Start, endX - cb1.Start, endY - rb1.Start));
            }
        }

        private void DrawSelectionBox(DrawingContext dc, Dictionary<int, AxisBand> colLookup, Dictionary<int, AxisBand> rowLookup)
        {
            if (!colLookup.TryGetValue(_owner.SelMinCol, out var c1) || !rowLookup.TryGetValue(_owner.SelMinRow, out var r1)) return;
            double x2 = colLookup.TryGetValue(_owner.SelMaxCol, out var c2) ? c2.Start + c2.Size : ActualWidth;
            double y2 = rowLookup.TryGetValue(_owner.SelMaxRow, out var r2) ? r2.Start + r2.Size : ActualHeight;

            var selRect = new Rect(c1.Start, r1.Start, Math.Max(4, x2 - c1.Start), Math.Max(4, y2 - r1.Start));
            if (_owner.SelMaxRow > _owner.SelMinRow || _owner.SelMaxCol > _owner.SelMinCol)
            {
                dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(28, 16, 124, 65)), null, selRect);
            }

            var excelGreen = new SolidColorBrush(Color.FromRgb(16, 124, 65));
            dc.DrawRectangle(null, new Pen(excelGreen, 2.0), selRect);
            dc.DrawRectangle(excelGreen, new Pen(Brushes.White, 1.0), new Rect(selRect.Right - 3.5, selRect.Bottom - 3.5, 7, 7));

            if (_owner._isFillDragging &&
                colLookup.TryGetValue(_owner._fillTargetEndCol, out var fc2) &&
                rowLookup.TryGetValue(_owner._fillTargetEndRow, out var fr2))
            {
                var fillRect = new Rect(c1.Start, r1.Start, Math.Max(4, (fc2.Start + fc2.Size) - c1.Start), Math.Max(4, (fr2.Start + fr2.Size) - r1.Start));
                dc.DrawRectangle(null, new Pen(Brushes.DimGray, 1.5) { DashStyle = DashStyles.Dash }, fillRect);
            }
        }

        private void DrawCharts(DrawingContext dc, List<AxisBand> cols, List<AxisBand> rows)
        {
            if (_owner._worksheet.Charts.Count == 0) return;

            var colMap = cols.ToDictionary(c => c.Index);
            var rowMap = rows.ToDictionary(r => r.Index);

            foreach (var chart in _owner._worksheet.Charts)
            {
                double x = colMap.TryGetValue(chart.PositionColumn, out var cb) ? cb.Start : RowHeaderWidth + 320;
                double y = rowMap.TryGetValue(chart.PositionRow, out var rb) ? rb.Start : ColHeaderHeight + 40;
                double cw = chart.Width * _owner._zoomScale;
                double ch = chart.Height * _owner._zoomScale;

                var cardRect = new Rect(x, y, cw, ch);
                dc.DrawRoundedRectangle(Brushes.White, new Pen(new SolidColorBrush(Color.FromRgb(203, 213, 225)), 1.2), cardRect, 6, 6);
                DrawChartBody(dc, chart, cardRect);
            }
        }

        private void DrawChartBody(DrawingContext dc, SpreadsheetChartModel chart, Rect rect)
        {
            var tf = new Typeface("Yu Gothic UI");
            var titleFt = new FormattedText(chart.Title, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight,
                new Typeface(new FontFamily("Yu Gothic UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal),
                12 * _owner._zoomScale, new SolidColorBrush(Color.FromRgb(30, 41, 59)), 1.0);
            dc.DrawText(titleFt, new Point(rect.X + (rect.Width - titleFt.Width) / 2.0, rect.Y + 8));

            var data = new List<(string Label, double Val)>();
            for (int r = chart.StartRow; r <= chart.EndRow; r++)
            {
                string lbl = _owner._worksheet.TryGetCell(r, chart.CategoryColumn)?.Value ?? $"R{r}";
                string raw = _owner._worksheet.TryGetCell(r, chart.ValueColumn)?.Value ?? "0";
                double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double v);
                data.Add((lbl, v));
            }

            if (data.Count == 0) return;
            var plot = new Rect(rect.X + 34, rect.Y + 34, Math.Max(20, rect.Width - 52), Math.Max(20, rect.Height - 60));
            double maxV = Math.Max(1.0, data.Max(d => Math.Abs(d.Val)));
            Color[] palette =
            {
                Color.FromRgb(16, 124, 65), Color.FromRgb(24, 90, 189), Color.FromRgb(237, 125, 49),
                Color.FromRgb(255, 192, 0), Color.FromRgb(91, 155, 213), Color.FromRgb(112, 173, 71)
            };

            if (chart.ChartKind == OfficeChartKind.Pie)
            {
                double sum = data.Sum(d => Math.Max(0, d.Val));
                if (sum <= 0) return;
                double radius = Math.Min(plot.Width, plot.Height) * 0.42;
                var center = new Point(plot.X + plot.Width / 2, plot.Y + plot.Height / 2);
                double startAngle = -Math.PI / 2;

                for (int i = 0; i < data.Count; i++)
                {
                    double sweep = (Math.Max(0, data[i].Val) / sum) * Math.PI * 2;
                    if (sweep <= 0.001) continue;
                    var p1 = new Point(center.X + radius * Math.Cos(startAngle), center.Y + radius * Math.Sin(startAngle));
                    var p2 = new Point(center.X + radius * Math.Cos(startAngle + sweep), center.Y + radius * Math.Sin(startAngle + sweep));
                    var geo = new StreamGeometry();
                    using (var g = geo.Open())
                    {
                        g.BeginFigure(center, true, true);
                        g.LineTo(p1, true, false);
                        g.ArcTo(p2, new Size(radius, radius), 0, sweep > Math.PI, SweepDirection.Clockwise, true, false);
                    }
                    geo.Freeze();
                    dc.DrawGeometry(new SolidColorBrush(palette[i % palette.Length]), new Pen(Brushes.White, 1.5), geo);
                    startAngle += sweep;
                }

                return;
            }

            dc.DrawLine(new Pen(Brushes.Gray, 1), plot.BottomLeft, plot.BottomRight);
            dc.DrawLine(new Pen(Brushes.Gray, 1), plot.TopLeft, plot.BottomLeft);

            if (chart.ChartKind == OfficeChartKind.Line || chart.ChartKind == OfficeChartKind.Area)
            {
                var linePen = new Pen(new SolidColorBrush(palette[0]), 2.2);
                Point? prev = null;
                for (int i = 0; i < data.Count; i++)
                {
                    double px = plot.X + (data.Count == 1 ? plot.Width / 2 : i * plot.Width / (data.Count - 1));
                    double py = plot.Bottom - (Math.Max(0, data[i].Val) / maxV) * plot.Height;
                    var cur = new Point(px, py);
                    if (prev.HasValue) dc.DrawLine(linePen, prev.Value, cur);
                    dc.DrawEllipse(new SolidColorBrush(palette[0]), new Pen(Brushes.White, 1), cur, 3.5, 3.5);
                    prev = cur;
                }

                return;
            }

            double barStep = plot.Width / data.Count;
            double barW = Math.Max(6, barStep * 0.6);
            for (int i = 0; i < data.Count; i++)
            {
                double bh = (Math.Max(0, data[i].Val) / maxV) * plot.Height;
                double bx = plot.X + i * barStep + (barStep - barW) / 2;
                double by = plot.Bottom - bh;
                dc.DrawRectangle(new SolidColorBrush(palette[i % palette.Length]), null, new Rect(bx, by, barW, bh));

                var lblFt = new FormattedText(data[i].Label, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 9.5, Brushes.DimGray, 1.0);
                dc.DrawText(lblFt, new Point(bx, plot.Bottom + 2));
            }
        }

        private void DrawHeaders(DrawingContext dc, List<AxisBand> cols, List<AxisBand> rows, double w, double h)
        {
            var hdrBg = new SolidColorBrush(Color.FromRgb(243, 244, 246));
            var activeHdrBg = new SolidColorBrush(Color.FromRgb(211, 227, 218));
            var hdrPen = new Pen(new SolidColorBrush(Color.FromRgb(209, 213, 219)), 1.0);
            var tf = new Typeface("Yu Gothic UI");

            dc.DrawRectangle(hdrBg, null, new Rect(0, 0, w, ColHeaderHeight));
            dc.DrawRectangle(hdrBg, null, new Rect(0, 0, RowHeaderWidth, h));

            foreach (var c in cols)
            {
                bool active = c.Index >= _owner.SelMinCol && c.Index <= _owner.SelMaxCol;
                var rect = new Rect(c.Start, 0, c.Size, ColHeaderHeight);
                if (active) dc.DrawRectangle(activeHdrBg, null, rect);
                dc.DrawLine(hdrPen, rect.TopRight, rect.BottomRight);

                string colTxt = FormulaEvaluator.ToCellReference(1, c.Index).TrimEnd('1');
                var ft = new FormattedText(colTxt, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 11.5,
                    active ? new SolidColorBrush(Color.FromRgb(16, 124, 65)) : new SolidColorBrush(Color.FromRgb(55, 65, 81)), 1.0);
                dc.DrawText(ft, new Point(rect.X + (rect.Width - ft.Width) / 2.0, (rect.Height - ft.Height) / 2.0));
            }

            foreach (var r in rows)
            {
                bool active = r.Index >= _owner.SelMinRow && r.Index <= _owner.SelMaxRow;
                var rect = new Rect(0, r.Start, RowHeaderWidth, r.Size);
                if (active) dc.DrawRectangle(activeHdrBg, null, rect);
                dc.DrawLine(hdrPen, rect.BottomLeft, rect.BottomRight);

                var ft = new FormattedText(r.Index.ToString(), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 11.0,
                    active ? new SolidColorBrush(Color.FromRgb(16, 124, 65)) : new SolidColorBrush(Color.FromRgb(55, 65, 81)), 1.0);
                dc.DrawText(ft, new Point((RowHeaderWidth - ft.Width) / 2.0, rect.Y + (rect.Height - ft.Height) / 2.0));
            }

            dc.DrawLine(hdrPen, new Point(0, ColHeaderHeight), new Point(w, ColHeaderHeight));
            dc.DrawLine(hdrPen, new Point(RowHeaderWidth, 0), new Point(RowHeaderWidth, h));
            dc.DrawRectangle(hdrBg, hdrPen, new Rect(0, 0, RowHeaderWidth, ColHeaderHeight));
        }
    }
}
