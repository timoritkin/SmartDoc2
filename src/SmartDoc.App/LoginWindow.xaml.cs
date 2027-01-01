using System.Windows;
using System.Windows.Input;
using SmartDoc.Core.Data;
using SmartDoc.Core.Security;
using KeyEventArgs = System.Windows.Input.KeyEventArgs;

namespace SmartDoc.App;

public partial class LoginWindow : Window
{
    private const string PasswordHashKey = "AppPasswordHash";
    private readonly SmartDocDatabase _db;
    private readonly bool _isFirstSetup;

    public LoginWindow(SmartDocDatabase db)
    {
        InitializeComponent();
        _db = db;

        string? existingHash = _db.GetSetting(PasswordHashKey);
        _isFirstSetup = string.IsNullOrWhiteSpace(existingHash);

        if (_isFirstSetup)
        {
            SubtitleText.Text = "הפעלה ראשונה — יש להגדיר סיסמה להגנה על נתוני המטופלים";
            ConfirmPanel.Visibility = Visibility.Visible;
            SubmitButton.Content = "הגדר סיסמה והיכנס";
            Height = 370;
        }

        Loaded += (_, _) => PasswordBox.Focus();
    }

    private void PasswordBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            Submit();
        }
    }

    private void SubmitButton_Click(object sender, RoutedEventArgs e) => Submit();

    private void Submit()
    {
        ErrorText.Visibility = Visibility.Collapsed;
        string pwd = PasswordBox.Password;

        if (string.IsNullOrWhiteSpace(pwd))
        {
            ShowError("נא להזין סיסמה.");
            return;
        }

        if (_isFirstSetup)
        {
            if (pwd.Length < 4)
            {
                ShowError("הסיסמה חייבת להכיל לפחות 4 תווים.");
                return;
            }
            if (pwd != ConfirmPasswordBox.Password)
            {
                ShowError("הסיסמאות אינן תואמות.");
                return;
            }

            _db.SetSetting(PasswordHashKey, PasswordHasher.HashPassword(pwd));
            DialogResult = true;
            return;
        }

        string storedHash = _db.GetSetting(PasswordHashKey) ?? string.Empty;
        if (!PasswordHasher.VerifyPassword(pwd, storedHash))
        {
            ShowError("סיסמה שגויה. נסה שנית.");
            PasswordBox.Clear();
            PasswordBox.Focus();
            return;
        }

        DialogResult = true;
    }

    private void ShowError(string message)
    {
        ErrorText.Text = message;
        ErrorText.Visibility = Visibility.Visible;
    }
}
