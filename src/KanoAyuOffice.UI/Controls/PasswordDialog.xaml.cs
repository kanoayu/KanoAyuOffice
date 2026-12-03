using System.Windows;

namespace KanoAyuOffice.UI.Controls;

public enum PasswordDialogMode
{
    UnlockPrompt,
    ConfigureProtection
}

public enum PasswordDialogOutcome
{
    Cancelled,
    Applied,
    Cleared
}

public partial class PasswordDialog : Window
{
    private readonly PasswordDialogMode _mode;

    public string EnteredPassword { get; private set; } = string.Empty;

    public PasswordDialogOutcome Outcome { get; private set; } = PasswordDialogOutcome.Cancelled;

    public PasswordDialog(
        PasswordDialogMode mode,
        string documentLabel,
        string currentPassword = "",
        string errorMessage = "")
    {
        InitializeComponent();
        _mode = mode;

        ConfigureModeUi(documentLabel, currentPassword, errorMessage);
        Loaded += (_, _) => MainPasswordBox.Focus();
    }

    public static void AttachSafeOwner(Window dialog, DependencyObject? sourceElement)
    {
        Window? owner = sourceElement == null ? null : GetWindow(sourceElement);
        if (owner != null && owner.IsLoaded && owner.IsVisible)
        {
            dialog.Owner = owner;
            dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            return;
        }

        dialog.WindowStartupLocation = WindowStartupLocation.CenterScreen;
    }

    private void ConfigureModeUi(string documentLabel, string currentPassword, string errorMessage)
    {
        if (_mode == PasswordDialogMode.UnlockPrompt)
        {
            Title = "パスワードの入力";
            TitleHeaderText.Text = "パスワードで保護された文書";
            DescriptionText.Text = $"「{documentLabel}」を開くにはパスワードを入力してください。";
            OkButton.Content = "ロック解除";
        }
        else
        {
            Title = "ドキュメントのパスワード保護";
            TitleHeaderText.Text = "パスワード保護の設定 (AES-256 Agile)";
            bool isProtected = !string.IsNullOrEmpty(currentPassword);
            DescriptionText.Text = isProtected
                ? $"「{documentLabel}」は現在パスワードで保護されています。新しいパスワードを設定するか、解除できます。"
                : $"「{documentLabel}」を MS Office 互換 (AES-256 / SHA-512) で暗号化して保存します。";
            ConfirmPanel.Visibility = Visibility.Visible;
            ClearPasswordBtn.Visibility = isProtected ? Visibility.Visible : Visibility.Collapsed;
            OkButton.Content = "設定する";
            PasswordLabel.Text = "新しいパスワード:";
        }

        if (!string.IsNullOrWhiteSpace(errorMessage))
        {
            ShowError(errorMessage);
        }
    }

    private void OnToggleShowPassword(object sender, RoutedEventArgs e)
    {
        bool show = ShowPasswordCheck.IsChecked == true;
        if (show)
        {
            PlainPasswordBox.Text = MainPasswordBox.Password;
            PlainConfirmBox.Text = ConfirmPasswordBox.Password;
            MainPasswordBox.Visibility = Visibility.Collapsed;
            ConfirmPasswordBox.Visibility = Visibility.Collapsed;
            PlainPasswordBox.Visibility = Visibility.Visible;
            PlainConfirmBox.Visibility = Visibility.Visible;
            return;
        }

        MainPasswordBox.Password = PlainPasswordBox.Text;
        ConfirmPasswordBox.Password = PlainConfirmBox.Text;
        PlainPasswordBox.Visibility = Visibility.Collapsed;
        PlainConfirmBox.Visibility = Visibility.Collapsed;
        MainPasswordBox.Visibility = Visibility.Visible;
        ConfirmPasswordBox.Visibility = Visibility.Visible;
    }

    private void OnOkClick(object sender, RoutedEventArgs e)
    {
        string pwd = ShowPasswordCheck.IsChecked == true ? PlainPasswordBox.Text : MainPasswordBox.Password;
        if (string.IsNullOrEmpty(pwd))
        {
            ShowError("パスワードを入力してください。");
            return;
        }

        if (_mode == PasswordDialogMode.ConfigureProtection)
        {
            string confirm = ShowPasswordCheck.IsChecked == true ? PlainConfirmBox.Text : ConfirmPasswordBox.Password;
            if (!string.Equals(pwd, confirm, StringComparison.Ordinal))
            {
                ShowError("確認用パスワードが一致しません。");
                return;
            }
        }

        EnteredPassword = pwd;
        Outcome = PasswordDialogOutcome.Applied;
        DialogResult = true;
    }

    private void OnClearClick(object sender, RoutedEventArgs e)
    {
        EnteredPassword = string.Empty;
        Outcome = PasswordDialogOutcome.Cleared;
        DialogResult = true;
    }

    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        Outcome = PasswordDialogOutcome.Cancelled;
        DialogResult = false;
    }

    private void ShowError(string message)
    {
        ErrorText.Text = message;
        ErrorBanner.Visibility = Visibility.Visible;
    }
}
