using System;
using System.Windows;

namespace KanoAyuOffice.UI.Controls;

public sealed record FindReplaceRequest(string FindText, string ReplaceText, bool MatchCase);

public partial class FindReplaceDialog : Window
{
    public event EventHandler<FindReplaceRequest>? FindNextRequested;
    public event EventHandler<FindReplaceRequest>? ReplaceRequested;
    public event EventHandler<FindReplaceRequest>? ReplaceAllRequested;

    public FindReplaceDialog()
    {
        InitializeComponent();
        Loaded += (_, _) => FindBox.Focus();
    }

    public void SetStatus(string text) => StatusLabel.Text = text;

    private FindReplaceRequest BuildRequest() =>
        new(FindBox.Text, ReplaceBox.Text, MatchCaseCheck.IsChecked == true);

    private void OnFindNextClick(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrEmpty(FindBox.Text))
        {
            FindNextRequested?.Invoke(this, BuildRequest());
        }
    }

    private void OnReplaceClick(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrEmpty(FindBox.Text))
        {
            ReplaceRequested?.Invoke(this, BuildRequest());
        }
    }

    private void OnReplaceAllClick(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrEmpty(FindBox.Text))
        {
            ReplaceAllRequested?.Invoke(this, BuildRequest());
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
