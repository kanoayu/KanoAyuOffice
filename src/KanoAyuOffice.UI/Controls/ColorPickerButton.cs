using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Shapes;

namespace KanoAyuOffice.UI.Controls;

public sealed class ColorPickerButton : Button
{
    private static readonly string[] ThemeHexColors =
    {
        "FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47",
        "F2F2F2", "7F7F7F", "D0CECE", "D6DCE4", "D9E2F3", "FCE4D6", "EDEDED", "FFF2CC", "DDEBF7", "E2EFDA",
        "D9D9D9", "595959", "AEAAAA", "ACB9CA", "B4C6E7", "F8CBAD", "DBDBDB", "FFE699", "BDD7EE", "C6E0B4",
        "BFBFBF", "3F3F3F", "757070", "8497B0", "8EAADB", "F4B183", "C9C9C9", "FFD966", "9BC2E6", "A9D08E"
    };

    private static readonly string[] StandardHexColors =
    {
        "C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0"
    };

    private Popup? _popup;
    private readonly Border _indicatorBar;
    private readonly TextBlock _labelBlock;

    public string SelectedColorHex
    {
        get => (string)GetValue(SelectedColorHexProperty);
        set => SetValue(SelectedColorHexProperty, value);
    }

    public static readonly DependencyProperty SelectedColorHexProperty =
        DependencyProperty.Register(nameof(SelectedColorHex), typeof(string), typeof(ColorPickerButton),
            new PropertyMetadata("000000", OnSelectedColorChanged));

    public string LabelText
    {
        get => (string)GetValue(LabelTextProperty);
        set => SetValue(LabelTextProperty, value);
    }

    public static readonly DependencyProperty LabelTextProperty =
        DependencyProperty.Register(nameof(LabelText), typeof(string), typeof(ColorPickerButton),
            new PropertyMetadata("A", OnLabelChanged));

    public event EventHandler<string>? ColorSelected;

    public ColorPickerButton()
    {
        Padding = new Thickness(6, 3, 6, 3);
        Margin = new Thickness(1, 0, 1, 0);
        Background = Brushes.Transparent;
        BorderThickness = new Thickness(0);
        Cursor = System.Windows.Input.Cursors.Hand;

        _labelBlock = new TextBlock
        {
            Text = LabelText,
            FontWeight = FontWeights.Bold,
            FontSize = 12,
            HorizontalAlignment = HorizontalAlignment.Center
        };

        _indicatorBar = new Border
        {
            Height = 3.5,
            Width = 18,
            CornerRadius = new CornerRadius(1),
            Margin = new Thickness(0, 1, 0, 0),
            Background = Brushes.Black
        };

        var stack = new StackPanel { Orientation = Orientation.Vertical, HorizontalAlignment = HorizontalAlignment.Center };
        stack.Children.Add(_labelBlock);
        stack.Children.Add(_indicatorBar);

        var row = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        row.Children.Add(stack);
        row.Children.Add(new TextBlock { Text = " ▾", FontSize = 9, Foreground = Brushes.Gray, VerticalAlignment = VerticalAlignment.Center });
        Content = row;

        Click += OnButtonClick;
    }

    private static void OnSelectedColorChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        if (d is ColorPickerButton btn)
        {
            btn.UpdateSwatch();
        }
    }

    private static void OnLabelChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        if (d is ColorPickerButton btn)
        {
            btn._labelBlock.Text = e.NewValue?.ToString() ?? "A";
        }
    }

    private void UpdateSwatch()
    {
        string hex = (SelectedColorHex ?? string.Empty).Trim().TrimStart('#');
        if (string.IsNullOrEmpty(hex) || hex.Equals("Transparent", StringComparison.OrdinalIgnoreCase))
        {
            _indicatorBar.Background = Brushes.Transparent;
            _indicatorBar.BorderBrush = Brushes.LightGray;
            _indicatorBar.BorderThickness = new Thickness(1);
            return;
        }

        try
        {
            var col = (Color)ColorConverter.ConvertFromString("#" + hex);
            _indicatorBar.Background = new SolidColorBrush(col);
            _indicatorBar.BorderThickness = new Thickness(0);
        }
        catch
        {
        }
    }

    private void OnButtonClick(object sender, RoutedEventArgs e)
    {
        EnsurePopup();
        _popup!.IsOpen = !_popup.IsOpen;
    }

    private void EnsurePopup()
    {
        if (_popup != null) return;

        var root = new StackPanel { Margin = new Thickness(8) };
        root.Children.Add(new TextBlock { Text = "テーマの色", FontSize = 11, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 4) });

        var themeGrid = new UniformGrid { Columns = 10 };
        foreach (string hex in ThemeHexColors)
        {
            themeGrid.Children.Add(CreateColorCell(hex));
        }

        root.Children.Add(themeGrid);
        root.Children.Add(new TextBlock { Text = "標準の色", FontSize = 11, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 8, 0, 4) });

        var stdGrid = new UniformGrid { Columns = 10 };
        foreach (string hex in StandardHexColors)
        {
            stdGrid.Children.Add(CreateColorCell(hex));
        }

        root.Children.Add(stdGrid);

        var clearBtn = new Button
        {
            Content = "色なし / 自動",
            Margin = new Thickness(0, 8, 0, 0),
            Padding = new Thickness(6, 4, 6, 4),
            Background = new SolidColorBrush(Color.FromRgb(243, 244, 246)),
            BorderBrush = new SolidColorBrush(Color.FromRgb(209, 213, 219)),
            BorderThickness = new Thickness(1)
        };
        clearBtn.Click += (_, _) => SelectHex(string.Empty);
        root.Children.Add(clearBtn);

        _popup = new Popup
        {
            PlacementTarget = this,
            Placement = PlacementMode.Bottom,
            StaysOpen = false,
            Child = new Border
            {
                Background = Brushes.White,
                BorderBrush = new SolidColorBrush(Color.FromRgb(209, 213, 219)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Child = root
            }
        };
    }

    private Button CreateColorCell(string hex)
    {
        var color = (Color)ColorConverter.ConvertFromString("#" + hex);
        var b = new Button
        {
            Width = 18,
            Height = 18,
            Margin = new Thickness(1.5),
            Background = new SolidColorBrush(color),
            BorderBrush = new SolidColorBrush(Color.FromRgb(200, 200, 200)),
            BorderThickness = new Thickness(0.8),
            ToolTip = "#" + hex,
            Cursor = System.Windows.Input.Cursors.Hand
        };
        b.Click += (_, _) => SelectHex(hex);
        return b;
    }

    private void SelectHex(string hex)
    {
        SelectedColorHex = hex;
        if (_popup != null) _popup.IsOpen = false;
        ColorSelected?.Invoke(this, hex);
    }
}
