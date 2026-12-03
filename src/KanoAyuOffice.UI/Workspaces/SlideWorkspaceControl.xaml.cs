using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.VBA;
using KanoAyuOffice.Core.Word;
using KanoAyuOffice.UI.Controls;
using Microsoft.Win32;
using Path = System.IO.Path;

namespace KanoAyuOffice.UI.Workspaces;

public enum SlideViewModeKind
{
    Normal,
    SlideSorter,
    NotesPage,
    ReadingView
}

public partial class SlideWorkspaceControl : UserControl, IDocumentWorkspace
{
    private PresentationModel _presentation = new();
    private int _currentSlideIdx;
    private SlideShapeModel? _selectedShape;
    private string _currentFilePath = string.Empty;
    private bool _isModified;
    private bool _suppressSync = true;
    private SlideViewModeKind _viewMode = SlideViewModeKind.Normal;
    private Point _dragStart;
    private bool _isDraggingShape;
    private bool _showGuides;
    private readonly Stack<List<SlideShapeModel>> _undoShapes = new();
    private readonly Stack<List<SlideShapeModel>> _redoShapes = new();

    public DocumentKind Kind => DocumentKind.PowerPointPresentation;
    public string DocumentTitle => string.IsNullOrEmpty(_currentFilePath) ? _presentation.Title : Path.GetFileName(_currentFilePath);
    public string CurrentFilePath => _currentFilePath;
    public bool IsModified => _isModified;
    public SlideViewModeKind ViewMode => _viewMode;

    public event EventHandler? StateChanged;
    public event EventHandler<string>? RequestOpenFile;

    private SlideModel CurrentSlide => _presentation.Slides.Count > 0
        ? _presentation.Slides[Math.Clamp(_currentSlideIdx, 0, _presentation.Slides.Count - 1)]
        : new SlideModel();

    public SlideWorkspaceControl()
    {
        InitializeComponent();
        AddinHostPane.AttachBridge(new SlideAddinBridge(
            () => _presentation,
            () => _currentSlideIdx,
            () => Dispatcher.Invoke(() =>
            {
                _isModified = true;
                RefreshAll();
                NotifyStateChanged();
            })));
        RefreshAddinRibbon();
        RefreshAll();
        _isModified = false;
    }

    public void NewDocument()
    {
        if (!ConfirmClose()) return;
        _presentation = new PresentationModel();
        _currentSlideIdx = 0;
        _selectedShape = null;
        _currentFilePath = string.Empty;
        _isModified = false;
        RefreshAll();
        NotifyStateChanged();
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
                _presentation = PresentationIO.Load(filePath, password);
                if (_presentation.Slides.Count == 0) _presentation.Slides.Add(new SlideModel());
                _currentSlideIdx = 0;
                _selectedShape = null;
                _undoShapes.Clear();
                _redoShapes.Clear();
                _currentFilePath = Path.GetExtension(filePath).Equals(".potx", StringComparison.OrdinalIgnoreCase) ? string.Empty : filePath;
                _isModified = false;
                RecentFilesService.AddRecent(filePath, DocumentKind.PowerPointPresentation);
                RefreshAll();
                NotifyStateChanged();
                string lockTag = string.IsNullOrEmpty(_presentation.DocumentPassword) ? string.Empty : " 🔒";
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
                MessageBox.Show($"読み込みエラー:\n{ex.Message}", "KanoAyu PowerPoint", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
        }
    }

    public bool Save()
    {
        if (string.IsNullOrEmpty(_currentFilePath)) return SaveAs();
        return SaveToPath(_currentFilePath);
    }

    public bool SaveAs()
    {
        var sfd = new SaveFileDialog
        {
            Filter = "PowerPoint プレゼンテーション (*.pptx)|*.pptx|マクロ有効 (*.pptm)|*.pptm|PowerPoint 97-2003 (*.ppt)|*.ppt|PowerPoint テンプレート (*.potx)|*.potx",
            DefaultExt = ".pptx",
            FileName = string.IsNullOrEmpty(_currentFilePath) ? "Presentation1.pptx" : Path.GetFileName(_currentFilePath)
        };
        if (sfd.ShowDialog() != true) return false;
        return SaveToPath(sfd.FileName);
    }

    private bool SaveToPath(string path)
    {
        try
        {
            PresentationIO.Save(_presentation, path);
            _currentFilePath = path;
            _isModified = false;
            RecentFilesService.AddRecent(path, DocumentKind.PowerPointPresentation);
            DocumentHistoryService.RecordVersion(
                path,
                DocumentKind.PowerPointPresentation,
                $"スライド {_presentation.Slides.Count} 枚",
                "上書き保存",
                HistorySnapshotKind.AutoOnSave);
            NotifyStateChanged();
            string lockTag = string.IsNullOrEmpty(_presentation.DocumentPassword) ? string.Empty : " 🔒暗号化済";
            StatusText.Text = $"保存しました: {Path.GetFileName(path)}{lockTag} ({DateTime.Now:HH:mm:ss})";
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"保存エラー:\n{ex.Message}", "KanoAyu PowerPoint", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
    }

    private double CanvasLogicalWidth => Math.Max(480, _presentation.SlideWidthPt * (96.0 / 72.0));
    private double CanvasLogicalHeight => Math.Max(360, _presentation.SlideHeightPt * (96.0 / 72.0));

    public bool ConfirmClose()
    {
        if (!_isModified) return true;
        var res = MessageBox.Show($"'{DocumentTitle}' の変更内容を保存しますか？", "KanoAyu PowerPoint", MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
        if (res == MessageBoxResult.Yes) return Save();
        return res == MessageBoxResult.No;
    }

    private void NotifyStateChanged() => StateChanged?.Invoke(this, EventArgs.Empty);

    private void RefreshAll()
    {
        RenderMainSlide();
        RebuildThumbnails();
        if (_viewMode == SlideViewModeKind.SlideSorter)
        {
            RebuildSlideSorter();
        }

        SyncControlsFromSlide();
    }

    private void SyncControlsFromSlide()
    {
        _suppressSync = true;
        try
        {
            var slide = CurrentSlide;
            NotesTextBox.Text = slide.Notes;
            SlideCounterText.Text = $"スライド {_currentSlideIdx + 1} / {_presentation.Slides.Count}";

            foreach (ComboBoxItem ci in TransitionCombo.Items)
            {
                if (ci.Tag?.ToString() == slide.Transition.ToString())
                {
                    TransitionCombo.SelectedItem = ci;
                    break;
                }
            }

            if (_selectedShape != null)
            {
                foreach (ComboBoxItem ci in AnimationCombo.Items)
                {
                    if (ci.Tag?.ToString() == _selectedShape.Animation.ToString())
                    {
                        AnimationCombo.SelectedItem = ci;
                        break;
                    }
                }
            }
        }
        finally
        {
            _suppressSync = false;
        }
    }

    private void RebuildThumbnails()
    {
        ThumbnailStack.Children.Clear();
        for (int i = 0; i < _presentation.Slides.Count; i++)
        {
            int idx = i;
            var slide = _presentation.Slides[i];
            bool active = idx == _currentSlideIdx;

            var thumbCanvas = new Canvas
            {
                Width = CanvasLogicalWidth,
                Height = CanvasLogicalHeight,
                Background = ConvertBrush(slide.BackgroundColorHex, Brushes.White),
                IsHitTestVisible = false
            };

            foreach (var shp in slide.Shapes)
            {
                thumbCanvas.Children.Add(BuildReadOnlyShapeVisual(shp));
            }

            var previewBox = new Border
            {
                Width = 176,
                Height = 99,
                BorderBrush = active ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : new SolidColorBrush(Color.FromRgb(203, 213, 225)),
                BorderThickness = new Thickness(active ? 2.5 : 1),
                CornerRadius = new CornerRadius(4),
                Child = new Viewbox { Child = thumbCanvas }
            };

            var row = new StackPanel { Orientation = Orientation.Vertical, Margin = new Thickness(0, 0, 0, 10), Cursor = Cursors.Hand };
            row.Children.Add(previewBox);
            row.Children.Add(new TextBlock
            {
                Text = $"{idx + 1}. {slide.Title}",
                FontSize = 11,
                FontWeight = active ? FontWeights.Bold : FontWeights.Normal,
                Foreground = active ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : new SolidColorBrush(Color.FromRgb(55, 65, 81)),
                TextTrimming = TextTrimming.CharacterEllipsis,
                Margin = new Thickness(2, 3, 2, 0)
            });

            row.MouseLeftButtonDown += (_, _) =>
            {
                _currentSlideIdx = idx;
                _selectedShape = null;
                RefreshAll();
            };

            ThumbnailStack.Children.Add(row);
        }
    }

    private void RenderMainSlide()
    {
        SlideCanvas.Children.Clear();
        SlideCanvas.Width = CanvasLogicalWidth;
        SlideCanvas.Height = CanvasLogicalHeight;
        var slide = CurrentSlide;
        SlideCanvas.Background = ConvertBrush(slide.BackgroundColorHex, Brushes.White);

        if (_showGuides)
        {
            DrawCenterGuides();
        }

        foreach (var shp in slide.Shapes)
        {
            SlideCanvas.Children.Add(CreateInteractiveShapeVisual(shp));
        }

        if (_selectedShape != null && slide.Shapes.Contains(_selectedShape))
        {
            DrawSelectionAdorner(_selectedShape);
        }
    }

    private void DrawCenterGuides()
    {
        double w = CanvasLogicalWidth;
        double h = CanvasLogicalHeight;
        var dash = new DoubleCollection { 4, 4 };
        var stroke = new SolidColorBrush(Color.FromArgb(140, 239, 68, 68));
        SlideCanvas.Children.Add(new Line { X1 = w / 2, X2 = w / 2, Y1 = 0, Y2 = h, Stroke = stroke, StrokeThickness = 1, StrokeDashArray = dash, IsHitTestVisible = false });
        SlideCanvas.Children.Add(new Line { X1 = 0, X2 = w, Y1 = h / 2, Y2 = h / 2, Stroke = stroke, StrokeThickness = 1, StrokeDashArray = dash, IsHitTestVisible = false });
    }

    private FrameworkElement BuildReadOnlyShapeVisual(SlideShapeModel model)
    {
        var box = new Border
        {
            Width = Math.Max(16, model.Width),
            Height = Math.Max(16, model.Height),
            Background = Brushes.Transparent
        };
        Canvas.SetLeft(box, model.Left);
        Canvas.SetTop(box, model.Top);

        if (model.RotationDeg != 0)
        {
            box.RenderTransformOrigin = new Point(0.5, 0.5);
            box.RenderTransform = new RotateTransform(model.RotationDeg);
        }

        box.Child = BuildShapeInnerVisual(model, editable: false);
        return box;
    }

    private FrameworkElement CreateInteractiveShapeVisual(SlideShapeModel model)
    {
        bool isSel = ReferenceEquals(model, _selectedShape);
        var container = new Border
        {
            Width = Math.Max(16, model.Width),
            Height = Math.Max(16, model.Height),
            BorderBrush = isSel ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : Brushes.Transparent,
            BorderThickness = new Thickness(isSel ? 1.8 : 0),
            Background = Brushes.Transparent,
            Cursor = Cursors.SizeAll
        };
        Canvas.SetLeft(container, model.Left);
        Canvas.SetTop(container, model.Top);

        if (model.RotationDeg != 0)
        {
            container.RenderTransformOrigin = new Point(0.5, 0.5);
            container.RenderTransform = new RotateTransform(model.RotationDeg);
        }

        container.Child = BuildShapeInnerVisual(model, editable: true);

        container.MouseLeftButtonDown += (s, e) =>
        {
            _selectedShape = model;
            _dragStart = e.GetPosition(SlideCanvas);
            _isDraggingShape = true;
            container.CaptureMouse();
            RenderMainSlide();
            SyncControlsFromSlide();
        };

        container.MouseMove += (s, e) =>
        {
            if (!_isDraggingShape || !ReferenceEquals(_selectedShape, model)) return;
            var cur = e.GetPosition(SlideCanvas);
            model.Left = Math.Max(0, model.Left + cur.X - _dragStart.X);
            model.Top = Math.Max(0, model.Top + cur.Y - _dragStart.Y);
            _dragStart = cur;
            _isModified = true;
            RenderMainSlide();
        };

        container.MouseLeftButtonUp += (s, e) =>
        {
            if (_isDraggingShape)
            {
                _isDraggingShape = false;
                container.ReleaseMouseCapture();
                RebuildThumbnails();
                NotifyStateChanged();
            }
        };

        return container;
    }

    private FrameworkElement BuildShapeInnerVisual(SlideShapeModel model, bool editable)
    {
        if (model.ImageData != null && model.ImageData.Length > 0)
        {
            try
            {
                var bi = new BitmapImage();
                bi.BeginInit();
                bi.StreamSource = new MemoryStream(model.ImageData);
                bi.CacheOption = BitmapCacheOption.OnLoad;
                bi.EndInit();
                bi.Freeze();
                return new Image { Source = bi, Stretch = Stretch.Fill };
            }
            catch { }
        }

        if (model.Table != null && model.Table.Rows.Count > 0)
        {
            var grid = new Grid { Background = Brushes.White };
            for (int r = 0; r < model.Table.Rows.Count; r++) grid.RowDefinitions.Add(new RowDefinition());
            int colCount = Math.Max(1, model.Table.Rows.Max(r => r.Count));
            for (int c = 0; c < colCount; c++) grid.ColumnDefinitions.Add(new ColumnDefinition());

            for (int r = 0; r < model.Table.Rows.Count; r++)
            {
                for (int c = 0; c < model.Table.Rows[r].Count; c++)
                {
                    var cellBorder = new Border
                    {
                        BorderBrush = new SolidColorBrush(Color.FromRgb(148, 163, 184)),
                        BorderThickness = new Thickness(0.8),
                        Background = r == 0 ? new SolidColorBrush(Color.FromRgb(226, 232, 240)) : Brushes.White,
                        Padding = new Thickness(4)
                    };
                    cellBorder.Child = new TextBlock
                    {
                        Text = model.Table.Rows[r][c],
                        FontSize = 13,
                        FontWeight = r == 0 ? FontWeights.Bold : FontWeights.Normal,
                        VerticalAlignment = VerticalAlignment.Center
                    };
                    Grid.SetRow(cellBorder, r);
                    Grid.SetColumn(cellBorder, c);
                    grid.Children.Add(cellBorder);
                }
            }

            return grid;
        }

        if (model.WordArtPreset.HasValue)
        {
            var waElem = new WordArtCanvasElement();
            waElem.UpdatePreview(new WordWordArtModel
            {
                Text = model.Text,
                Preset = model.WordArtPreset.Value,
                FontSizePt = model.FontSizePt,
                FontFamily = model.FontFamily,
                FillColorHex = model.TextColorHex,
                OutlineColorHex = string.IsNullOrEmpty(model.OutlineColorHex) ? "1E3A8A" : model.OutlineColorHex,
                OutlineThicknessPt = model.WordArtPreset == WordArtPresetKind.ClassicOutline ? 2.0 : 1.4,
                HasShadow = model.WordArtHasShadow,
                Alignment = model.Alignment
            });
            return waElem;
        }

        var root = new Grid();
        if (model.ShapeKind != ShapeKind.TextBox)
        {
            Shape geom = CreateVectorShape(model.ShapeKind);
            geom.Fill = model.FillColorHex.Equals("Transparent", StringComparison.OrdinalIgnoreCase)
                ? Brushes.Transparent
                : ConvertBrush(model.FillColorHex, Brushes.SteelBlue);
            geom.Stroke = string.IsNullOrEmpty(model.OutlineColorHex)
                ? Brushes.Transparent
                : ConvertBrush(model.OutlineColorHex, Brushes.White);
            geom.StrokeThickness = Math.Max(1.0, model.OutlineWidthPt);
            root.Children.Add(geom);
        }

        if (editable)
        {
            var tb = new TextBox
            {
                Text = model.Text,
                FontFamily = new FontFamily(string.IsNullOrWhiteSpace(model.FontFamily) ? "Yu Gothic UI" : model.FontFamily),
                FontSize = model.FontSizePt,
                FontWeight = model.IsBold ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = model.IsItalic ? FontStyles.Italic : FontStyles.Normal,
                TextDecorations = model.IsUnderline ? TextDecorations.Underline : null,
                Foreground = ConvertBrush(model.TextColorHex, Brushes.Black),
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                AcceptsReturn = true,
                TextWrapping = TextWrapping.Wrap,
                VerticalContentAlignment = VerticalAlignment.Center,
                TextAlignment = model.Alignment switch
                {
                    TextAlignmentKind.Left => TextAlignment.Left,
                    TextAlignmentKind.Right => TextAlignment.Right,
                    _ => TextAlignment.Center
                }
            };
            tb.TextChanged += (_, _) =>
            {
                model.Text = tb.Text;
                _isModified = true;
                if (ReferenceEquals(model, CurrentSlide.Shapes.FirstOrDefault()))
                {
                    CurrentSlide.Title = tb.Text.Split('\n')[0];
                }
                NotifyStateChanged();
            };
            tb.LostFocus += (_, _) => RebuildThumbnails();
            root.Children.Add(tb);
        }
        else if (!string.IsNullOrEmpty(model.Text))
        {
            root.Children.Add(new TextBlock
            {
                Text = model.Text,
                FontFamily = new FontFamily(string.IsNullOrWhiteSpace(model.FontFamily) ? "Yu Gothic UI" : model.FontFamily),
                FontSize = model.FontSizePt,
                FontWeight = model.IsBold ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = model.IsItalic ? FontStyles.Italic : FontStyles.Normal,
                TextDecorations = model.IsUnderline ? TextDecorations.Underline : null,
                Foreground = ConvertBrush(model.TextColorHex, Brushes.Black),
                TextWrapping = TextWrapping.Wrap,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = model.Alignment switch
                {
                    TextAlignmentKind.Left => HorizontalAlignment.Left,
                    TextAlignmentKind.Right => HorizontalAlignment.Right,
                    _ => HorizontalAlignment.Center
                }
            });
        }

        return root;
    }

    private static Shape CreateVectorShape(ShapeKind kind)
    {
        return kind switch
        {
            ShapeKind.RoundedRectangle => new Rectangle { RadiusX = 16, RadiusY = 16 },
            ShapeKind.Ellipse => new Ellipse(),
            ShapeKind.Triangle => MakePoly(new[] { (0.5, 0.0), (1.0, 1.0), (0.0, 1.0) }),
            ShapeKind.Diamond => MakePoly(new[] { (0.5, 0.0), (1.0, 0.5), (0.5, 1.0), (0.0, 0.5) }),
            ShapeKind.Pentagon => MakePoly(new[] { (0.5, 0.0), (1.0, 0.38), (0.81, 1.0), (0.19, 1.0), (0.0, 0.38) }),
            ShapeKind.Hexagon => MakePoly(new[] { (0.25, 0.0), (0.75, 0.0), (1.0, 0.5), (0.75, 1.0), (0.25, 1.0), (0.0, 0.5) }),
            ShapeKind.Star5 => MakePoly(new[] { (0.5, 0.0), (0.62, 0.35), (1.0, 0.35), (0.69, 0.57), (0.81, 0.95), (0.5, 0.72), (0.19, 0.95), (0.31, 0.57), (0.0, 0.35), (0.38, 0.35) }),
            ShapeKind.RightArrow => MakePoly(new[] { (0.0, 0.25), (0.6, 0.25), (0.6, 0.0), (1.0, 0.5), (0.6, 1.0), (0.6, 0.75), (0.0, 0.75) }),
            ShapeKind.LeftArrow => MakePoly(new[] { (0.4, 0.0), (0.4, 0.25), (1.0, 0.25), (1.0, 0.75), (0.4, 0.75), (0.4, 1.0), (0.0, 0.5) }),
            ShapeKind.UpArrow => MakePoly(new[] { (0.5, 0.0), (1.0, 0.4), (0.75, 0.4), (0.75, 1.0), (0.25, 1.0), (0.25, 0.4), (0.0, 0.4) }),
            ShapeKind.DownArrow => MakePoly(new[] { (0.25, 0.0), (0.75, 0.0), (0.75, 0.6), (1.0, 0.6), (0.5, 1.0), (0.0, 0.6), (0.25, 0.6) }),
            ShapeKind.Callout => MakePoly(new[] { (0.0, 0.0), (1.0, 0.0), (1.0, 0.75), (0.45, 0.75), (0.25, 1.0), (0.28, 0.75), (0.0, 0.75) }),
            ShapeKind.Line => MakePoly(new[] { (0.0, 0.45), (1.0, 0.45), (1.0, 0.55), (0.0, 0.55) }),
            _ => new Rectangle()
        };
    }

    private static Polygon MakePoly((double X, double Y)[] pts)
    {
        var poly = new Polygon { Stretch = Stretch.Fill };
        foreach (var (x, y) in pts) poly.Points.Add(new Point(x, y));
        return poly;
    }

    private void DrawSelectionAdorner(SlideShapeModel model)
    {
        var anchors = new[]
        {
            ("TL", 0.0, 0.0, Cursors.SizeNWSE),
            ("TC", 0.5, 0.0, Cursors.SizeNS),
            ("TR", 1.0, 0.0, Cursors.SizeNESW),
            ("ML", 0.0, 0.5, Cursors.SizeWE),
            ("MR", 1.0, 0.5, Cursors.SizeWE),
            ("BL", 0.0, 1.0, Cursors.SizeNESW),
            ("BC", 0.5, 1.0, Cursors.SizeNS),
            ("BR", 1.0, 1.0, Cursors.SizeNWSE)
        };

        foreach (var (tag, xr, yr, cur) in anchors)
        {
            var handle = new Rectangle
            {
                Width = 9,
                Height = 9,
                Fill = Brushes.White,
                Stroke = new SolidColorBrush(Color.FromRgb(196, 62, 28)),
                StrokeThickness = 1.6,
                Cursor = cur
            };
            Canvas.SetLeft(handle, model.Left + model.Width * xr - 4.5);
            Canvas.SetTop(handle, model.Top + model.Height * yr - 4.5);

            bool resizing = false;
            Point lastPt = default;
            handle.MouseLeftButtonDown += (s, e) => { resizing = true; lastPt = e.GetPosition(SlideCanvas); handle.CaptureMouse(); e.Handled = true; };
            handle.MouseMove += (s, e) =>
            {
                if (!resizing) return;
                var pt = e.GetPosition(SlideCanvas);
                double dx = pt.X - lastPt.X;
                double dy = pt.Y - lastPt.Y;
                if (tag.Contains('L')) { model.Left += dx; model.Width = Math.Max(20, model.Width - dx); }
                if (tag.Contains('R')) { model.Width = Math.Max(20, model.Width + dx); }
                if (tag.Contains('T')) { model.Top += dy; model.Height = Math.Max(20, model.Height - dy); }
                if (tag.Contains('B')) { model.Height = Math.Max(20, model.Height + dy); }
                lastPt = pt;
                _isModified = true;
                RenderMainSlide();
            };
            handle.MouseLeftButtonUp += (s, e) =>
            {
                resizing = false;
                handle.ReleaseMouseCapture();
                RebuildThumbnails();
                NotifyStateChanged();
            };

            SlideCanvas.Children.Add(handle);
        }
    }

    private void OnCanvasBackgroundClick(object sender, MouseButtonEventArgs e)
    {
        if (ReferenceEquals(e.OriginalSource, SlideCanvas))
        {
            _selectedShape = null;
            RenderMainSlide();
        }
    }

    private void OnWorkspacePreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.F5)
        {
            StartSlideShow(fromStart: true);
            e.Handled = true;
        }
        else if (e.Key == Key.Delete && _selectedShape != null && Keyboard.FocusedElement is not TextBox)
        {
            PushSlideUndo();
            CurrentSlide.Shapes.Remove(_selectedShape);
            _selectedShape = null;
            _isModified = true;
            RefreshAll();
            NotifyStateChanged();
        }
        else if (Keyboard.Modifiers == ModifierKeys.Control && Keyboard.FocusedElement is not TextBox)
        {
            if (e.Key == Key.Z) { OnUndoClick(sender, e); e.Handled = true; }
            else if (e.Key == Key.Y) { OnRedoClick(sender, e); e.Handled = true; }
            else if (e.Key == Key.D) { OnDuplicateShapeClick(sender, e); e.Handled = true; }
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
            Filter = "PowerPoint プレゼンテーション (*.pptx;*.pptm;*.potx;*.ppt)|*.pptx;*.pptm;*.potx;*.ppt|すべて (*.*)|*.*"
        };
        if (ofd.ShowDialog() == true) LoadFile(ofd.FileName);
    }

    private void OnAddSlideClick(object sender, RoutedEventArgs e)
    {
        var s = new SlideModel { Title = $"スライド {_presentation.Slides.Count + 1}" };
        s.Shapes.Add(new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            Text = "タイトルを入力",
            Left = 60,
            Top = 40,
            Width = 840,
            Height = 70,
            FillColorHex = "Transparent",
            TextColorHex = "1E293B",
            FontSizePt = 32,
            IsBold = true
        });
        _presentation.Slides.Insert(_currentSlideIdx + 1, s);
        _currentSlideIdx++;
        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnDuplicateSlideClick(object sender, RoutedEventArgs e)
    {
        var src = CurrentSlide;
        var clone = new SlideModel
        {
            Title = src.Title + " (コピー)",
            BackgroundColorHex = src.BackgroundColorHex,
            Notes = src.Notes,
            Transition = src.Transition
        };
        foreach (var sh in src.Shapes)
        {
            clone.Shapes.Add(new SlideShapeModel
            {
                ShapeKind = sh.ShapeKind,
                Text = sh.Text,
                Left = sh.Left,
                Top = sh.Top,
                Width = sh.Width,
                Height = sh.Height,
                FillColorHex = sh.FillColorHex,
                OutlineColorHex = sh.OutlineColorHex,
                TextColorHex = sh.TextColorHex,
                FontSizePt = sh.FontSizePt,
                IsBold = sh.IsBold,
                ImageData = sh.ImageData,
                WordArtPreset = sh.WordArtPreset,
                FontFamily = sh.FontFamily,
                WordArtHasShadow = sh.WordArtHasShadow
            });
        }
        _presentation.Slides.Insert(_currentSlideIdx + 1, clone);
        _currentSlideIdx++;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnDeleteSlideClick(object sender, RoutedEventArgs e)
    {
        if (_presentation.Slides.Count <= 1) return;
        _presentation.Slides.RemoveAt(_currentSlideIdx);
        _currentSlideIdx = Math.Clamp(_currentSlideIdx, 0, _presentation.Slides.Count - 1);
        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnMoveSlideUpClick(object sender, RoutedEventArgs e)
    {
        if (_currentSlideIdx <= 0) return;
        var s = CurrentSlide;
        _presentation.Slides.RemoveAt(_currentSlideIdx);
        _presentation.Slides.Insert(_currentSlideIdx - 1, s);
        _currentSlideIdx--;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnMoveSlideDownClick(object sender, RoutedEventArgs e)
    {
        if (_currentSlideIdx >= _presentation.Slides.Count - 1) return;
        var s = CurrentSlide;
        _presentation.Slides.RemoveAt(_currentSlideIdx);
        _presentation.Slides.Insert(_currentSlideIdx + 1, s);
        _currentSlideIdx++;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnToggleShapeBold(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.IsBold = !_selectedShape.IsBold;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnFontSizeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressSync || FontSizeCombo == null || _selectedShape == null) return;
        if (FontSizeCombo.SelectedItem is ComboBoxItem ci && double.TryParse(ci.Content?.ToString(), out double sz))
        {
            _selectedShape.FontSizePt = sz;
            _isModified = true;
            RefreshAll();
            NotifyStateChanged();
        }
    }

    private void OnFillColorSelected(object? s, string hex)
    {
        if (_selectedShape == null) return;
        _selectedShape.FillColorHex = string.IsNullOrEmpty(hex) ? "Transparent" : hex;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnTextColorSelected(object? s, string hex)
    {
        if (_selectedShape == null) return;
        _selectedShape.TextColorHex = string.IsNullOrEmpty(hex) ? "000000" : hex;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnDeleteShapeClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        CurrentSlide.Shapes.Remove(_selectedShape);
        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnInsertTextBox(object sender, RoutedEventArgs e)
    {
        var tb = new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            Text = "テキストを入力",
            Left = 140,
            Top = 180,
            Width = 360,
            Height = 70,
            FillColorHex = "Transparent",
            TextColorHex = "1E293B",
            FontSizePt = 20
        };
        CurrentSlide.Shapes.Add(tb);
        _selectedShape = tb;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnInsertShapeTag(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string kindName) return;
        if (!Enum.TryParse<ShapeKind>(kindName, out var kind)) kind = ShapeKind.Rectangle;
        var shp = new SlideShapeModel
        {
            ShapeKind = kind,
            Text = kind.ToString(),
            Left = 220,
            Top = 150,
            Width = 220,
            Height = 140,
            FillColorHex = "185ABD",
            OutlineColorHex = "FFFFFF",
            TextColorHex = "FFFFFF",
            FontSizePt = 16
        };
        CurrentSlide.Shapes.Add(shp);
        _selectedShape = shp;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnInsertTableClick(object sender, RoutedEventArgs e)
    {
        var tbl = new SlideTableModel { RowCount = 3, ColumnCount = 3 };
        tbl.Rows.Add(new List<string> { "項目", "Q1", "Q2" });
        tbl.Rows.Add(new List<string> { "製品A", "120", "150" });
        tbl.Rows.Add(new List<string> { "製品B", "80", "110" });

        var shp = new SlideShapeModel { Left = 140, Top = 140, Width = 520, Height = 180, Table = tbl };
        CurrentSlide.Shapes.Add(shp);
        _selectedShape = shp;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnInsertImageClick(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog { Filter = "画像ファイル (*.png;*.jpg;*.bmp)|*.png;*.jpg;*.bmp" };
        if (ofd.ShowDialog() != true) return;
        var shp = new SlideShapeModel
        {
            Left = 180,
            Top = 120,
            Width = 340,
            Height = 240,
            ImageData = File.ReadAllBytes(ofd.FileName)
        };
        CurrentSlide.Shapes.Add(shp);
        _selectedShape = shp;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnInsertWordArtClick(object sender, RoutedEventArgs e)
    {
        var dlg = new WordArtDialog("KanoAyuOffice") { Owner = Window.GetWindow(this) };
        if (dlg.ShowDialog() != true) return;

        WordWordArtModel wa = dlg.ResultModel;
        var shp = new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            WordArtPreset = wa.Preset,
            WordArtHasShadow = wa.HasShadow,
            FontFamily = wa.FontFamily,
            Text = wa.Text,
            Left = 180,
            Top = 180,
            Width = 600,
            Height = 140,
            FillColorHex = "Transparent",
            OutlineColorHex = wa.OutlineColorHex,
            TextColorHex = wa.FillColorHex,
            FontSizePt = wa.FontSizePt,
            IsBold = true,
            Alignment = wa.Alignment
        };

        CurrentSlide.Shapes.Add(shp);
        _selectedShape = shp;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnApplyTheme(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string themeName) return;
        if (!Enum.TryParse<SlideThemeKind>(themeName, out var theme)) return;
        _presentation.ThemeKind = theme;

        var (bg, titleFg, accent) = theme switch
        {
            SlideThemeKind.DarkSlate => ("0F172A", "F8FAFC", "38BDF8"),
            SlideThemeKind.OceanBlue => ("F0F9FF", "0C4A6E", "0284C7"),
            SlideThemeKind.WarmSunset => ("FFF7ED", "7C2D12", "EA580C"),
            SlideThemeKind.Emerald => ("ECFDF5", "064E3B", "059669"),
            SlideThemeKind.Violet => ("F5F3FF", "4C1D95", "7C3AED"),
            SlideThemeKind.MinimalGray => ("F3F4F6", "111827", "4B5563"),
            SlideThemeKind.RoyalGold => ("1C1917", "FEF3C7", "D97706"),
            _ => ("FFFFFF", "1F497D", "4472C4")
        };

        foreach (var s in _presentation.Slides)
        {
            s.BackgroundColorHex = bg;
            foreach (var sh in s.Shapes)
            {
                if (sh.ShapeKind == ShapeKind.TextBox) sh.TextColorHex = titleFg;
                else sh.FillColorHex = accent;
            }
        }

        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnSlideBgSelected(object? s, string hex)
    {
        CurrentSlide.BackgroundColorHex = string.IsNullOrEmpty(hex) ? "FFFFFF" : hex;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnTransitionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressSync || TransitionCombo == null) return;
        if (TransitionCombo.SelectedItem is ComboBoxItem ci && ci.Tag is string tag && Enum.TryParse<SlideTransitionKind>(tag, out var tr))
        {
            CurrentSlide.Transition = tr;
            _isModified = true;
            NotifyStateChanged();
        }
    }

    private void OnAnimationChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressSync || AnimationCombo == null || _selectedShape == null) return;
        if (AnimationCombo.SelectedItem is ComboBoxItem ci && ci.Tag is string tag && Enum.TryParse<AnimationTypeKind>(tag, out var anim))
        {
            _selectedShape.Animation = anim;
            _isModified = true;
            NotifyStateChanged();
        }
    }

    private void OnNotesChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressSync || NotesTextBox == null) return;
        CurrentSlide.Notes = NotesTextBox.Text;
        _isModified = true;
        NotifyStateChanged();
    }

    private void OnViewNormalClick(object sender, RoutedEventArgs e) => SetViewMode(SlideViewModeKind.Normal);
    private void OnViewSorterClick(object sender, RoutedEventArgs e) => SetViewMode(SlideViewModeKind.SlideSorter);
    private void OnViewNotesClick(object sender, RoutedEventArgs e) => SetViewMode(SlideViewModeKind.NotesPage);
    private void OnViewReadingClick(object sender, RoutedEventArgs e) => SetViewMode(SlideViewModeKind.ReadingView);

    /// <summary>
    /// Switches the PowerPoint workspace view mode among Normal, Slide Sorter, Notes Page, and Reading View.
    /// </summary>
    public void SetViewMode(SlideViewModeKind mode)
    {
        _viewMode = mode;

        if (ViewNormalBtn != null) ViewNormalBtn.IsChecked = mode == SlideViewModeKind.Normal;
        if (ViewSorterBtn != null) ViewSorterBtn.IsChecked = mode == SlideViewModeKind.SlideSorter;
        if (ViewNotesBtn != null) ViewNotesBtn.IsChecked = mode == SlideViewModeKind.NotesPage;
        if (ViewReadingBtn != null) ViewReadingBtn.IsChecked = mode == SlideViewModeKind.ReadingView;

        if (NormalWorkspaceGrid == null || SlideSorterView == null) return;

        bool isSorter = mode == SlideViewModeKind.SlideSorter;
        NormalWorkspaceGrid.Visibility = isSorter ? Visibility.Collapsed : Visibility.Visible;
        SlideSorterView.Visibility = isSorter ? Visibility.Visible : Visibility.Collapsed;

        if (isSorter)
        {
            RebuildSlideSorter();
            if (StatusText != null) StatusText.Text = "スライド一覧表示 (ダブルクリックで編集に戻る)";
            return;
        }

        bool isReading = mode == SlideViewModeKind.ReadingView;
        bool isNotes = mode == SlideViewModeKind.NotesPage;

        if (ThumbnailCol != null) ThumbnailCol.Width = isReading ? new GridLength(0) : new GridLength(210);
        if (ThumbnailPane != null) ThumbnailPane.Visibility = isReading ? Visibility.Collapsed : Visibility.Visible;

        if (StageContainerGrid != null)
        {
            StageContainerGrid.Background = isReading
                ? new SolidColorBrush(Color.FromRgb(30, 41, 59))
                : new SolidColorBrush(Color.FromRgb(229, 231, 235));
        }

        if (NotesRow != null && NotesPane != null)
        {
            bool showNotes = isNotes || (!isReading && NotesPaneToggle?.IsChecked == true);
            NotesPane.Visibility = showNotes ? Visibility.Visible : Visibility.Collapsed;
            NotesRow.Height = isNotes
                ? new GridLength(1, GridUnitType.Star)
                : (showNotes ? new GridLength(95) : new GridLength(0));
        }

        if (StatusText != null)
        {
            StatusText.Text = mode switch
            {
                SlideViewModeKind.NotesPage => "ノート表示",
                SlideViewModeKind.ReadingView => "閲覧表示",
                _ => "標準表示"
            };
        }
    }

    private void RebuildSlideSorter()
    {
        if (SlideSorterWrap == null) return;

        SlideSorterWrap.Children.Clear();
        for (int i = 0; i < _presentation.Slides.Count; i++)
        {
            int idx = i;
            SlideModel slide = _presentation.Slides[i];
            bool active = idx == _currentSlideIdx;

            var thumbCanvas = new Canvas
            {
                Width = CanvasLogicalWidth,
                Height = CanvasLogicalHeight,
                Background = ConvertBrush(slide.BackgroundColorHex, Brushes.White),
                IsHitTestVisible = false
            };

            foreach (SlideShapeModel shp in slide.Shapes)
            {
                thumbCanvas.Children.Add(BuildReadOnlyShapeVisual(shp));
            }

            var previewBox = new Border
            {
                Width = 256,
                Height = 144,
                BorderBrush = active ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : new SolidColorBrush(Color.FromRgb(203, 213, 225)),
                BorderThickness = new Thickness(active ? 2.5 : 1),
                CornerRadius = new CornerRadius(6),
                Background = Brushes.White,
                Child = new Viewbox { Child = thumbCanvas }
            };

            var card = new Border
            {
                Margin = new Thickness(0, 0, 16, 16),
                Padding = new Thickness(8),
                CornerRadius = new CornerRadius(8),
                Background = Brushes.White,
                BorderBrush = active ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : new SolidColorBrush(Color.FromRgb(226, 232, 240)),
                BorderThickness = new Thickness(1),
                Cursor = Cursors.Hand
            };

            var stack = new StackPanel();
            stack.Children.Add(previewBox);
            stack.Children.Add(new TextBlock
            {
                Text = $"{idx + 1}. {slide.Title}",
                FontSize = 12,
                FontWeight = active ? FontWeights.Bold : FontWeights.SemiBold,
                Foreground = active ? new SolidColorBrush(Color.FromRgb(196, 62, 28)) : new SolidColorBrush(Color.FromRgb(30, 41, 59)),
                Margin = new Thickness(2, 6, 2, 0),
                TextTrimming = TextTrimming.CharacterEllipsis
            });

            card.Child = stack;
            card.MouseLeftButtonDown += (_, e) =>
            {
                _currentSlideIdx = idx;
                _selectedShape = null;
                if (e.ClickCount >= 2)
                {
                    SetViewMode(SlideViewModeKind.Normal);
                }
                RefreshAll();
            };

            SlideSorterWrap.Children.Add(card);
        }
    }

    private void OnToggleNotesPane(object sender, RoutedEventArgs e)
    {
        if (_suppressSync || NotesPane == null || NotesPaneToggle == null || NotesRow == null) return;
        if (_viewMode is SlideViewModeKind.SlideSorter or SlideViewModeKind.ReadingView) return;

        bool show = NotesPaneToggle.IsChecked == true;
        NotesPane.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
        NotesRow.Height = show ? new GridLength(95) : new GridLength(0);
    }

    private void OnZoomChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (_suppressSync || SlideZoomScale == null || ZoomLabel == null) return;
        SlideZoomScale.ScaleX = e.NewValue;
        SlideZoomScale.ScaleY = e.NewValue;
        ZoomLabel.Text = $"{Math.Round(e.NewValue * 100)}%";
    }

    private void OnStartShowFromStart(object sender, RoutedEventArgs e) => StartSlideShow(fromStart: true);
    private void OnStartShowFromCurrent(object sender, RoutedEventArgs e) => StartSlideShow(fromStart: false);

    private void StartSlideShow(bool fromStart)
    {
        int slideIdx = fromStart ? 0 : _currentSlideIdx;
        var win = new Window
        {
            WindowStyle = WindowStyle.None,
            WindowState = WindowState.Maximized,
            Background = Brushes.Black,
            Topmost = true
        };

        var canvas = new Canvas { Width = 960, Height = 540 };
        var box = new Viewbox { Child = canvas, Stretch = Stretch.Uniform };
        win.Content = box;
        int revealStep = 0;

        void RenderShow()
        {
            canvas.Children.Clear();
            var slide = _presentation.Slides[slideIdx];
            canvas.Background = ConvertBrush(slide.BackgroundColorHex, Brushes.White);
            var animated = slide.Shapes.Where(s => s.Animation != AnimationTypeKind.None).ToList();

            foreach (var shp in slide.Shapes)
            {
                if (shp.Animation != AnimationTypeKind.None)
                {
                    int ord = animated.IndexOf(shp) + 1;
                    if (ord > revealStep) continue;
                }

                canvas.Children.Add(BuildReadOnlyShapeVisual(shp));
            }
        }

        void NextStep()
        {
            int animCount = _presentation.Slides[slideIdx].Shapes.Count(s => s.Animation != AnimationTypeKind.None);
            if (revealStep < animCount)
            {
                revealStep++;
                RenderShow();
                return;
            }

            if (slideIdx + 1 < _presentation.Slides.Count)
            {
                slideIdx++;
                revealStep = 0;
                RenderShow();
            }
            else
            {
                win.Close();
            }
        }

        win.MouseLeftButtonDown += (_, _) => NextStep();
        win.KeyDown += (_, ke) =>
        {
            if (ke.Key is Key.Right or Key.Down or Key.Space or Key.Enter) NextStep();
            else if (ke.Key is Key.Left or Key.Up or Key.Back && slideIdx > 0) { slideIdx--; revealStep = 0; RenderShow(); }
            else if (ke.Key == Key.Escape) win.Close();
        };

        RenderShow();
        win.ShowDialog();
    }

    private void OnOpenVbaIdeClick(object sender, RoutedEventArgs e)
    {
        var ide = new VbaIdeWindow(_presentation.VbaModules, presentation: _presentation, onExecutedOrChanged: () =>
        {
            _isModified = true;
            RefreshAll();
            NotifyStateChanged();
        })
        {
            Owner = Window.GetWindow(this)
        };
        ide.ShowDialog();
    }

    private void OnRunFirstMacroClick(object sender, RoutedEventArgs e)
    {
        if (_presentation.VbaModules.Count == 0) { OnOpenVbaIdeClick(sender, e); return; }
        try
        {
            VbaEditorService.ExecuteSlideMacro(_presentation.VbaModules, null, _presentation);
            _isModified = true;
            RefreshAll();
            NotifyStateChanged();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"マクロエラー:\n{ex.Message}", "KanoAyu VBA", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnOpenBackstageClick(object sender, RoutedEventArgs e)
    {
        string prot = string.IsNullOrEmpty(_presentation.DocumentPassword)
            ? "保護状態: パスワードなし"
            : "保護状態: 🔒 パスワード保護中 (AES-256 Agile)";
        Backstage.RefreshRecentList(_currentFilePath, $"スライド数: {_presentation.Slides.Count} / テーマ: {_presentation.ThemeKind}", prot);
        Backstage.Visibility = Visibility.Visible;
    }

    private void OnBackstageClose(object? s, EventArgs e) => Backstage.Visibility = Visibility.Collapsed;
    private void OnBackstageNew(object? s, EventArgs e) => NewDocument();
    private void OnBackstageOpen(object? s, EventArgs e) => ShowOpenDialog();
    private void OnBackstageOpenRecent(object? s, string path)
    {
        if (RecentFilesService.DetectDocumentKind(path) == DocumentKind.PowerPointPresentation)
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
    private void OnBackstagePassword(object? s, EventArgs e) => OpenPasswordDialog();
    private void OnBackstageHistory(object? s, EventArgs e) => OpenHistoryDialog();
    private void OnBackstagePrint(object? s, EventArgs e)
    {
        var pd = new PrintDialog();
        if (pd.ShowDialog() == true) pd.PrintVisual(SlideCanvas, DocumentTitle);
    }

    private static SlideShapeModel CloneShape(SlideShapeModel sh) => new()
    {
        ShapeKind = sh.ShapeKind,
        Text = sh.Text,
        Left = sh.Left,
        Top = sh.Top,
        Width = sh.Width,
        Height = sh.Height,
        FillColorHex = sh.FillColorHex,
        OutlineColorHex = sh.OutlineColorHex,
        OutlineWidthPt = sh.OutlineWidthPt,
        RotationDeg = sh.RotationDeg,
        TextColorHex = sh.TextColorHex,
        FontSizePt = sh.FontSizePt,
        FontFamily = sh.FontFamily,
        IsBold = sh.IsBold,
        IsItalic = sh.IsItalic,
        IsUnderline = sh.IsUnderline,
        Alignment = sh.Alignment,
        ImageData = sh.ImageData,
        Table = sh.Table,
        Animation = sh.Animation,
        WordArtPreset = sh.WordArtPreset,
        WordArtHasShadow = sh.WordArtHasShadow
    };

    private void PushSlideUndo()
    {
        _undoShapes.Push(CurrentSlide.Shapes.Select(CloneShape).ToList());
        _redoShapes.Clear();
    }

    private void OnUndoClick(object sender, RoutedEventArgs e)
    {
        if (_undoShapes.Count == 0) return;
        _redoShapes.Push(CurrentSlide.Shapes.Select(CloneShape).ToList());
        CurrentSlide.Shapes = _undoShapes.Pop();
        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnRedoClick(object sender, RoutedEventArgs e)
    {
        if (_redoShapes.Count == 0) return;
        _undoShapes.Push(CurrentSlide.Shapes.Select(CloneShape).ToList());
        CurrentSlide.Shapes = _redoShapes.Pop();
        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnDuplicateShapeClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        PushSlideUndo();
        SlideShapeModel copy = CloneShape(_selectedShape);
        copy.Left += 24;
        copy.Top += 24;
        CurrentSlide.Shapes.Add(copy);
        _selectedShape = copy;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnOpenLayoutMenu(object sender, RoutedEventArgs e)
    {
        if (LayoutMenuBtn.ContextMenu == null) return;
        LayoutMenuBtn.ContextMenu.PlacementTarget = LayoutMenuBtn;
        LayoutMenuBtn.ContextMenu.IsOpen = true;
    }

    private void OnApplySlideLayoutItem(object sender, RoutedEventArgs e)
    {
        if (sender is not MenuItem mi || mi.Tag is not string tag) return;
        if (!Enum.TryParse<SlideLayoutKind>(tag, out var layout)) return;

        PushSlideUndo();
        SlideModel slide = CurrentSlide;
        slide.Layout = layout;
        slide.Shapes.Clear();

        double w = CanvasLogicalWidth;
        if (layout == SlideLayoutKind.TitleSlide)
        {
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.TextBox, Text = "プレゼンタイトル", Left = 80, Top = 150, Width = w - 160, Height = 90, FillColorHex = "Transparent", TextColorHex = "1F497D", FontSizePt = 38, IsBold = true });
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.TextBox, Text = "サブタイトル・発表者名", Left = 80, Top = 260, Width = w - 160, Height = 60, FillColorHex = "Transparent", TextColorHex = "64748B", FontSizePt = 20 });
        }
        else if (layout == SlideLayoutKind.TitleAndContent)
        {
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.TextBox, Text = "スライド見出し", Left = 50, Top = 30, Width = w - 100, Height = 68, FillColorHex = "Transparent", TextColorHex = "1E293B", FontSizePt = 30, IsBold = true, Alignment = TextAlignmentKind.Left });
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.TextBox, Text = "• ポイント 1\n• ポイント 2\n• ポイント 3", Left = 50, Top = 120, Width = w - 100, Height = 360, FillColorHex = "Transparent", TextColorHex = "334155", FontSizePt = 20, Alignment = TextAlignmentKind.Left });
        }
        else if (layout == SlideLayoutKind.TwoContent)
        {
            double half = (w - 130) / 2.0;
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.TextBox, Text = "2カラム比較タイトル", Left = 50, Top = 30, Width = w - 100, Height = 68, FillColorHex = "Transparent", TextColorHex = "1E293B", FontSizePt = 28, IsBold = true, Alignment = TextAlignmentKind.Left });
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.RoundedRectangle, Text = "左側コンテンツ", Left = 50, Top = 120, Width = half, Height = 360, FillColorHex = "EFF6FF", OutlineColorHex = "93C5FD", TextColorHex = "1E3A8A", FontSizePt = 18 });
            slide.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.RoundedRectangle, Text = "右側コンテンツ", Left = 80 + half, Top = 120, Width = half, Height = 360, FillColorHex = "F0FDF4", OutlineColorHex = "86EFAC", TextColorHex = "14532D", FontSizePt = 18 });
        }

        _selectedShape = null;
        _isModified = true;
        RefreshAll();
        NotifyStateChanged();
    }

    private void OnFontFamilyChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressSync || _selectedShape == null || FontFamilyCombo?.SelectedItem is not ComboBoxItem ci || ci.Content is not string font) return;
        _selectedShape.FontFamily = font;
        _isModified = true;
        RefreshAll();
    }

    private void OnFontGrowClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.FontSizePt = Math.Min(96, _selectedShape.FontSizePt + 2);
        _isModified = true;
        RefreshAll();
    }

    private void OnFontShrinkClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.FontSizePt = Math.Max(8, _selectedShape.FontSizePt - 2);
        _isModified = true;
        RefreshAll();
    }

    private void OnToggleShapeItalic(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.IsItalic = !_selectedShape.IsItalic;
        _isModified = true;
        RefreshAll();
    }

    private void OnToggleShapeUnderline(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.IsUnderline = !_selectedShape.IsUnderline;
        _isModified = true;
        RefreshAll();
    }

    private void OnShapeAlignLeft(object sender, RoutedEventArgs e) => SetSelectedAlign(TextAlignmentKind.Left);
    private void OnShapeAlignCenter(object sender, RoutedEventArgs e) => SetSelectedAlign(TextAlignmentKind.Center);
    private void OnShapeAlignRight(object sender, RoutedEventArgs e) => SetSelectedAlign(TextAlignmentKind.Right);

    private void SetSelectedAlign(TextAlignmentKind align)
    {
        if (_selectedShape == null) return;
        _selectedShape.Alignment = align;
        _isModified = true;
        RefreshAll();
    }

    private void OnToggleShapeBullet(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        string[] lines = (_selectedShape.Text ?? string.Empty).Replace("\r\n", "\n").Split('\n');
        bool allBulleted = lines.All(l => l.TrimStart().StartsWith("• ", StringComparison.Ordinal));
        _selectedShape.Text = string.Join("\n", lines.Select(l => allBulleted ? l.Replace("• ", string.Empty) : "• " + l));
        _isModified = true;
        RefreshAll();
    }

    private void OnOutlineColorSelected(object? s, string hex)
    {
        if (_selectedShape == null) return;
        _selectedShape.OutlineColorHex = hex;
        _selectedShape.OutlineWidthPt = Math.Max(1.5, _selectedShape.OutlineWidthPt);
        _isModified = true;
        RefreshAll();
    }

    private void OnRotateShapeClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.RotationDeg = (_selectedShape.RotationDeg + 15) % 360;
        _isModified = true;
        RefreshAll();
    }

    private void OnBringFrontClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        CurrentSlide.Shapes.Remove(_selectedShape);
        CurrentSlide.Shapes.Add(_selectedShape);
        _isModified = true;
        RefreshAll();
    }

    private void OnSendBackClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        CurrentSlide.Shapes.Remove(_selectedShape);
        CurrentSlide.Shapes.Insert(0, _selectedShape);
        _isModified = true;
        RefreshAll();
    }

    private void OnCenterShapeHClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.Left = Math.Max(0, (CanvasLogicalWidth - _selectedShape.Width) / 2.0);
        _isModified = true;
        RefreshAll();
    }

    private void OnCenterShapeVClick(object sender, RoutedEventArgs e)
    {
        if (_selectedShape == null) return;
        _selectedShape.Top = Math.Max(0, (CanvasLogicalHeight - _selectedShape.Height) / 2.0);
        _isModified = true;
        RefreshAll();
    }

    private void OnInsertSlideFooterClick(object sender, RoutedEventArgs e)
    {
        for (int i = 0; i < _presentation.Slides.Count; i++)
        {
            _presentation.Slides[i].Shapes.Add(new SlideShapeModel
            {
                ShapeKind = ShapeKind.TextBox,
                Text = $"{i + 1} / {_presentation.Slides.Count}",
                Left = CanvasLogicalWidth - 110,
                Top = CanvasLogicalHeight - 40,
                Width = 90,
                Height = 28,
                FillColorHex = "Transparent",
                TextColorHex = "64748B",
                FontSizePt = 12,
                Alignment = TextAlignmentKind.Right
            });
        }

        _isModified = true;
        RefreshAll();
        StatusText.Text = "全スライドにスライド番号を追加しました。";
    }

    private void OnInsertSlideDateClick(object sender, RoutedEventArgs e)
    {
        CurrentSlide.Shapes.Add(new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            Text = DateTime.Now.ToString("yyyy/MM/dd"),
            Left = 36,
            Top = CanvasLogicalHeight - 40,
            Width = 140,
            Height = 28,
            FillColorHex = "Transparent",
            TextColorHex = "64748B",
            FontSizePt = 12,
            Alignment = TextAlignmentKind.Left
        });
        _isModified = true;
        RefreshAll();
    }

    private void OnSlideSize16x9Click(object sender, RoutedEventArgs e)
    {
        _presentation.SlideWidthPt = 720.0;
        _presentation.SlideHeightPt = 405.0;
        _isModified = true;
        RefreshAll();
        StatusText.Text = "スライドサイズを 16:9 ワイド画面に設定しました。";
    }

    private void OnSlideSize4x3Click(object sender, RoutedEventArgs e)
    {
        _presentation.SlideWidthPt = 720.0;
        _presentation.SlideHeightPt = 540.0;
        _isModified = true;
        RefreshAll();
        StatusText.Text = "スライドサイズを 4:3 標準に設定しました。";
    }

    private void OnToggleGuides(object sender, RoutedEventArgs e)
    {
        _showGuides = GuidesToggle?.IsChecked == true;
        RenderMainSlide();
    }

    private void OnPasswordProtectClick(object sender, RoutedEventArgs e) => OpenPasswordDialog();

    private void OpenPasswordDialog()
    {
        var dlg = new PasswordDialog(PasswordDialogMode.ConfigureProtection, DocumentTitle, _presentation.DocumentPassword);
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() != true) return;

        if (dlg.Outcome == PasswordDialogOutcome.Cleared)
        {
            _presentation.DocumentPassword = string.Empty;
            _isModified = true;
            NotifyStateChanged();
            StatusText.Text = "プレゼンテーションのパスワード保護を解除しました。";
            return;
        }

        if (dlg.Outcome == PasswordDialogOutcome.Applied)
        {
            _presentation.DocumentPassword = dlg.EnteredPassword;
            _isModified = true;
            NotifyStateChanged();
            StatusText.Text = "🔒 プレゼンテーションにパスワード保護を設定しました。";
        }
    }

    private void OnVersionHistoryClick(object sender, RoutedEventArgs e) => OpenHistoryDialog();

    private void OpenHistoryDialog()
    {
        var lines = _presentation.Slides.SelectMany((s, idx) =>
            new[] { $"スライド {idx + 1}: {s.Title}" }.Concat(
                s.Shapes.Where(sh => !string.IsNullOrWhiteSpace(sh.Text)).Select(sh => $"  - {sh.Text.Replace('\n', ' ')}")));

        var dlg = new VersionHistoryDialog(
            _currentFilePath,
            DocumentKind.PowerPointPresentation,
            $"スライド {_presentation.Slides.Count} 枚",
            string.Join("\n", lines),
            _presentation.DocumentPassword,
            () => Save());
        PasswordDialog.AttachSafeOwner(dlg, this);
        if (dlg.ShowDialog() == true && dlg.RestoredVersion && !string.IsNullOrEmpty(_currentFilePath))
        {
            LoadFile(_currentFilePath);
            StatusText.Text = "選択したバージョンに復元しました。";
        }
    }

    private static Brush ConvertBrush(string? hex, Brush fallback)
    {
        if (string.IsNullOrWhiteSpace(hex) || hex.Equals("Transparent", StringComparison.OrdinalIgnoreCase)) return Brushes.Transparent;
        try { return new SolidColorBrush((Color)ColorConverter.ConvertFromString("#" + hex.TrimStart('#'))); }
        catch { return fallback; }
    }

    private void OnCloseAddinPane(object? sender, EventArgs e) => AddinHostPane.Visibility = Visibility.Collapsed;

    private async void OnAddinManagerClick(object sender, RoutedEventArgs e)
    {
        await AddinRibbonHelper.OpenManagerAsync(
            this,
            OfficeHostKind.PowerPoint,
            RefreshAddinRibbon,
            entry => LaunchSlideAddin(entry, null));
    }

    private void RefreshAddinRibbon()
    {
        AddinRibbonHelper.PopulateButtons(
            AddinButtonsPanel,
            OfficeHostKind.PowerPoint,
            TryFindResource("RibbonButtonStyle") as Style,
            (entry, cmd) => _ = LaunchSlideAddin(entry, cmd));
    }

    private async Task LaunchSlideAddin(OfficeAddinEntry entry, OfficeAddinCommandModel? cmd)
    {
        if (entry.Kind == OfficeAddinKind.WebManifest)
        {
            AddinHostPane.Visibility = Visibility.Visible;
            await AddinHostPane.LoadAddinAsync(entry, cmd);
            return;
        }

        if (AddinRibbonHelper.TryRunVbaAddin(entry, mods => VbaEditorService.ExecuteSlideMacro(mods, null, _presentation)))
        {
            _isModified = true;
            RefreshAll();
            NotifyStateChanged();
        }
    }
}
