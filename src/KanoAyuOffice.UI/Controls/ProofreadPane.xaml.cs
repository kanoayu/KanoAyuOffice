using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Dockable Word proofreading panel displaying style metrics, detected writing issues, navigation, and one-click fixes.
/// </summary>
public partial class ProofreadPane : UserControl
{
    private Func<WordDocumentModel>? _docProvider;
    private bool _isInitializing = true;

    public event EventHandler? CloseRequested;

    public event EventHandler? DocumentMutated;

    public event EventHandler<(int BlockIndex, int CharOffset)>? NavigateRequested;

    public ProofreadPane()
    {
        InitializeComponent();
        _isInitializing = false;
    }

    public void BindDocumentProvider(Func<WordDocumentModel> provider)
    {
        _docProvider = provider;
        RefreshAnalysis();
    }

    public void RefreshAnalysis()
    {
        if (_isInitializing || _docProvider == null || IssuesPanel == null) return;

        WordDocumentModel doc = _docProvider();
        ProofreadOptions opts = BuildOptions();
        ProofreadReportModel report = ProofreadingService.Analyze(doc, opts);

        ErrorCountText.Text = $"誤り {report.ErrorCount}";
        WarningCountText.Text = $"注意 {report.WarningCount}";
        SuggestCountText.Text = $"提案 {report.SuggestionCount}";
        MetricsLine1.Text = $"文字数: {report.NonSpaceChars} (空白込 {report.TotalChars})  |  段落: {report.ParagraphCount} / 文: {report.SentenceCount}";
        MetricsLine2.Text = $"文体: {report.DominantStyleLabel}  |  読了目安: 約{report.ReadMinutes:0.0}分";

        int fixableCount = report.Issues.Count(i => i.CanAutoFix);
        FixAllBtn.Content = $"一括自動修正 ({fixableCount}件)";
        FixAllBtn.IsEnabled = fixableCount > 0;

        RebuildIssueCards(FilterIssues(report.Issues));
    }

    public int ApplyAllAutoFixes()
    {
        if (_docProvider == null) return 0;

        int count = ProofreadingService.ApplyAllFixes(_docProvider(), BuildOptions());
        if (count > 0)
        {
            DocumentMutated?.Invoke(this, EventArgs.Empty);
        }

        RefreshAnalysis();
        return count;
    }

    private ProofreadOptions BuildOptions()
    {
        var opts = new ProofreadOptions();
        if (FullWidthCheck?.IsChecked != true)
        {
            opts.DisabledRules.Add(ProofreadRuleKind.SpacingAndWidth);
        }

        return opts;
    }

    private List<ProofreadIssueModel> FilterIssues(List<ProofreadIssueModel> issues)
    {
        string tag = (FilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "All";
        Enum.TryParse<ProofreadFilterKind>(tag, out var filter);

        return filter switch
        {
            ProofreadFilterKind.ErrorsAndWarnings => issues.Where(i => i.Severity != ProofreadSeverityKind.Suggestion).ToList(),
            ProofreadFilterKind.SuggestionsOnly => issues.Where(i => i.Severity == ProofreadSeverityKind.Suggestion).ToList(),
            _ => issues
        };
    }

    private void RebuildIssueCards(List<ProofreadIssueModel> items)
    {
        IssuesPanel.Children.Clear();
        if (items.Count == 0)
        {
            IssuesPanel.Children.Add(CreateEmptyBanner());
            return;
        }

        foreach (ProofreadIssueModel issue in items)
        {
            IssuesPanel.Children.Add(CreateIssueCard(issue));
        }
    }

    private static Border CreateEmptyBanner()
    {
        return new Border
        {
            Background = new SolidColorBrush(Color.FromRgb(0xEC, 0xFD, 0xF5)),
            BorderBrush = new SolidColorBrush(Color.FromRgb(0x6E, 0xE7, 0xB7)),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(8),
            Padding = new Thickness(14),
            Child = new TextBlock
            {
                Text = "指摘事項はありません！\nとても読みやすく整った文章です。",
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                Foreground = new SolidColorBrush(Color.FromRgb(0x06, 0x5F, 0x46)),
                TextWrapping = TextWrapping.Wrap,
                HorizontalAlignment = HorizontalAlignment.Center,
                TextAlignment = TextAlignment.Center
            }
        };
    }

    private Border CreateIssueCard(ProofreadIssueModel issue)
    {
        var (badgeBg, badgeFg, badgeText) = issue.Severity switch
        {
            ProofreadSeverityKind.Error => (Color.FromRgb(0xFE, 0xE2, 0xE2), Color.FromRgb(0xB9, 0x1C, 0x1C), "誤り"),
            ProofreadSeverityKind.Warning => (Color.FromRgb(0xFE, 0xF3, 0xC7), Color.FromRgb(0xB4, 0x53, 0x09), "注意"),
            _ => (Color.FromRgb(0xDB, 0xEA, 0xFE), Color.FromRgb(0x1D, 0x4E, 0xD8), "提案")
        };

        var stack = new StackPanel();
        var topRow = new DockPanel { Margin = new Thickness(0, 0, 0, 5) };

        var badge = new Border
        {
            Background = new SolidColorBrush(badgeBg),
            CornerRadius = new CornerRadius(4),
            Padding = new Thickness(6, 2, 6, 2),
            Margin = new Thickness(0, 0, 6, 0),
            Child = new TextBlock { Text = badgeText, FontSize = 10.5, FontWeight = FontWeights.Bold, Foreground = new SolidColorBrush(badgeFg) }
        };
        DockPanel.SetDock(badge, Dock.Left);
        topRow.Children.Add(badge);

        var paraLbl = new TextBlock
        {
            Text = $"段落 {issue.ParagraphNumber}",
            FontSize = 10.5,
            Foreground = new SolidColorBrush(Color.FromRgb(0x64, 0x74, 0x8B)),
            VerticalAlignment = VerticalAlignment.Center
        };
        DockPanel.SetDock(paraLbl, Dock.Right);
        topRow.Children.Add(paraLbl);

        topRow.Children.Add(new TextBlock
        {
            Text = issue.CategoryLabel,
            FontSize = 11.5,
            FontWeight = FontWeights.SemiBold,
            Foreground = new SolidColorBrush(Color.FromRgb(0x1E, 0x29, 0x3B)),
            VerticalAlignment = VerticalAlignment.Center
        });
        stack.Children.Add(topRow);

        string diffText = issue.CanAutoFix
            ? $"「{issue.MatchedText}」 → 「{issue.SuggestedText}」"
            : issue.ContextSnippet;
        stack.Children.Add(new TextBlock
        {
            Text = diffText,
            FontSize = 12,
            FontWeight = FontWeights.Bold,
            Foreground = new SolidColorBrush(Color.FromRgb(0x0F, 0x17, 0x2A)),
            TextWrapping = TextWrapping.Wrap,
            Margin = new Thickness(0, 0, 0, 3)
        });

        stack.Children.Add(new TextBlock
        {
            Text = issue.Message,
            FontSize = 11,
            Foreground = new SolidColorBrush(Color.FromRgb(0x47, 0x55, 0x69)),
            TextWrapping = TextWrapping.Wrap,
            Margin = new Thickness(0, 0, 0, 8)
        });

        var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        var jumpBtn = new Button
        {
            Content = "移動",
            Padding = new Thickness(9, 4, 9, 4),
            FontSize = 11,
            Background = new SolidColorBrush(Color.FromRgb(0xF1, 0xF5, 0xF9)),
            Foreground = new SolidColorBrush(Color.FromRgb(0x33, 0x41, 0x55)),
            BorderBrush = new SolidColorBrush(Color.FromRgb(0xCB, 0xD5, 0xE1)),
            BorderThickness = new Thickness(1),
            Cursor = Cursors.Hand
        };
        jumpBtn.Click += (_, _) => NavigateRequested?.Invoke(this, (issue.BlockIndex, issue.StartIndex));
        actions.Children.Add(jumpBtn);

        if (issue.CanAutoFix)
        {
            var fixBtn = new Button
            {
                Content = "修正",
                Padding = new Thickness(11, 4, 11, 4),
                Margin = new Thickness(6, 0, 0, 0),
                FontSize = 11,
                FontWeight = FontWeights.SemiBold,
                Background = new SolidColorBrush(Color.FromRgb(0x18, 0x5A, 0xBD)),
                Foreground = Brushes.White,
                BorderThickness = new Thickness(0),
                Cursor = Cursors.Hand
            };
            fixBtn.Click += (_, _) => ApplySingleIssue(issue);
            actions.Children.Add(fixBtn);
        }

        stack.Children.Add(actions);

        return new Border
        {
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush(Color.FromRgb(0xE2, 0xE8, 0xF0)),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(8),
            Padding = new Thickness(10),
            Margin = new Thickness(0, 0, 0, 8),
            Child = stack
        };
    }

    private void ApplySingleIssue(ProofreadIssueModel issue)
    {
        if (_docProvider == null) return;

        if (ProofreadingService.ApplyFix(_docProvider(), issue))
        {
            DocumentMutated?.Invoke(this, EventArgs.Empty);
        }

        RefreshAnalysis();
    }

    private void OnRefreshClick(object sender, RoutedEventArgs e) => RefreshAnalysis();

    private void OnFixAllClick(object sender, RoutedEventArgs e) => ApplyAllAutoFixes();

    private void OnFilterChanged(object sender, SelectionChangedEventArgs e) => RefreshAnalysis();

    private void OnOptionChanged(object sender, RoutedEventArgs e) => RefreshAnalysis();

    private void OnCloseClick(object sender, RoutedEventArgs e) => CloseRequested?.Invoke(this, EventArgs.Empty);
}
