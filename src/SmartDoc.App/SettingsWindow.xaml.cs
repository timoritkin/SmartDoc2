using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SmartDoc.Core.Data;
using SmartDoc.Core.Security;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class SettingsWindow : Window
{
    private const string StartupRunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string StartupAppName = "SmartDoc";
    private const string DefaultEmailBody = "שלום {שם פרטי} {שם משפחה},\nמצורפים המסמכים שלך.\nבברכה";

    private readonly SmartDocDatabase _db;
    private readonly WordDocumentService _wordService;

    public bool DidMigrate { get; private set; }

    public SettingsWindow(SmartDocDatabase db, WordDocumentService wordService)
    {
        InitializeComponent();
        _db = db;
        _wordService = wordService;
        LoadSettings();
    }

    private void LoadSettings()
    {
        PatientsFolderBox.Text = _db.GetSetting("PatientsFolder") ?? Path.Combine(App.DataRoot, "Patients");
        PdfFolderBox.Text = _db.GetSetting("PdfFolder") ?? @"C:\dev\SmartDoc 2\patients";
        BackupsFolderBox.Text = _db.GetSetting("BackupsFolder") ?? Path.Combine(App.DataRoot, "Backups");
        DailyBackupFolderBox.Text = _db.GetSetting("DailyBackupFolder") ?? string.Empty;
        TemplatePathBox.Text = _db.GetSetting("DefaultTemplatePath") ?? Path.Combine(App.DataRoot, "Template", "Clalit mushlam template.docx");

        SnapshotsFolderBox.Text = _db.GetSetting("SnapshotsFolder") ?? Path.Combine(App.DataRoot, "Snapshots");
        SnapshotIntervalBox.Text = _db.GetSetting("SnapshotIntervalMinutes") ?? "2";
        SnapshotRetentionBox.Text = _db.GetSetting("SnapshotRetentionDays") ?? "30";
        SnapshotMaxPerDocBox.Text = _db.GetSetting("SnapshotMaxPerPatient") ?? "20";
        StartWithWindowsCheck.IsChecked = IsStartupEnabled();

        SmtpServerBox.Text = _db.GetSetting("SmtpServer") ?? "smtp.gmail.com";
        SmtpPortBox.Text = _db.GetSetting("SmtpPort") ?? "587";
        SmtpUserBox.Text = _db.GetSetting("SmtpUser") ?? string.Empty;
        string? encPass = _db.GetSetting("SmtpPasswordEncrypted");
        if (!string.IsNullOrEmpty(encPass))
        {
            try { SmtpPasswordBox.Password = DpapiProtector.Unprotect(encPass); } catch { }
        }
        EmailTemplateBox.Text = _db.GetSetting("DefaultEmailBody") ?? DefaultEmailBody;

        GoogleDriveFolderIdBox.Text = _db.GetSetting("GoogleDriveFolderId") ?? string.Empty;
        GoogleServiceAccountBox.Text = _db.GetSetting("GoogleServiceAccountPath") ?? string.Empty;

        UpdatePasswordStatus();
    }

    private void UpdatePasswordStatus()
    {
        bool hasPwd = !string.IsNullOrWhiteSpace(_db.GetSetting("AppPasswordHash"));
        PasswordStatusText.Text = hasPwd
            ? "סטטוס: התוכנה מוגנת כעת בסיסמה."
            : "סטטוס: לא הוגדרה סיסמה (התוכנה נפתחת ישירות).";
        RemovePasswordButton.IsEnabled = hasPwd;
    }

    private void BrowseFolder_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.Tag is not string boxName) return;
        if (FindName(boxName) is not TextBox targetBox) return;

        var dialog = new OpenFolderDialog();
        if (Directory.Exists(targetBox.Text)) dialog.InitialDirectory = targetBox.Text;
        if (dialog.ShowDialog(this) == true)
        {
            targetBox.Text = dialog.FolderName;
        }
    }

    private void BrowseServiceAccount_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Filter = "JSON Key Files (*.json)|*.json",
            Title = "בחר קובץ מפתח Google Service Account"
        };
        if (dialog.ShowDialog(this) == true)
        {
            GoogleServiceAccountBox.Text = dialog.FileName;
        }
    }

    private void ChooseTemplateButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Filter = "Word Documents (*.docx)|*.docx",
            Title = "בחר תבנית Word חדשה"
        };
        if (dialog.ShowDialog(this) != true) return;

        var missing = WordDocumentService.ValidateTemplate(dialog.FileName);
        if (missing.Count > 0)
        {
            MessageBox.Show(
                this,
                $"התבנית שנבחרה חסרה את השדות הנדרשים הבאים:\n{string.Join(", ", missing)}\n\nהתבנית לא הוחלפה.",
                "תבנית לא תקינה",
                MessageBoxButton.OK,
                MessageBoxImage.Warning,
                MessageBoxResult.OK,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        string destDir = Path.Combine(App.DataRoot, "Template");
        Directory.CreateDirectory(destDir);
        string destPath = Path.Combine(destDir, Path.GetFileName(dialog.FileName));
        if (!string.Equals(dialog.FileName, destPath, StringComparison.OrdinalIgnoreCase))
        {
            File.Copy(dialog.FileName, destPath, overwrite: true);
        }

        TemplatePathBox.Text = destPath;
        _db.SetSetting("DefaultTemplatePath", destPath);
        MessageBox.Show(this, "התבנית הוחלפה בהצלחה (תחול על מסמכים חדשים בלבד).", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
    }

    private void EditTemplateButton_Click(object sender, RoutedEventArgs e)
    {
        if (!File.Exists(TemplatePathBox.Text))
        {
            MessageBox.Show(this, "קובץ התבנית לא נמצא.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }
        Process.Start(new ProcessStartInfo(TemplatePathBox.Text) { UseShellExecute = true });
    }

    private void RestoreTemplateButton_Click(object sender, RoutedEventArgs e)
    {
        string[] candidates =
        [
            Path.Combine(AppContext.BaseDirectory, "template", "Clalit mushlam template.docx"),
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, @"..\..\..\..\..\template\Clalit mushlam template.docx")),
            @"C:\dev\SmartDoc 2\template\Clalit mushlam template.docx"
        ];
        string? original = candidates.FirstOrDefault(File.Exists);
        if (original is null)
        {
            MessageBox.Show(this, "קובץ התבנית המקורי לא נמצא.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        string destPath = Path.Combine(App.DataRoot, "Template", "Clalit mushlam template.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(destPath)!);
        File.Copy(original, destPath, overwrite: true);
        TemplatePathBox.Text = destPath;
        _db.SetSetting("DefaultTemplatePath", destPath);
        MessageBox.Show(this, "התבנית המקורית שוחזרה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
    }

    private void OpenMigrationButton_Click(object sender, RoutedEventArgs e)
    {
        var win = new MigrationWindow(_db, _wordService) { Owner = this };
        win.ShowDialog();
        if (win.DidImport) DidMigrate = true;
    }

    private void BackupNowButton_Click(object sender, RoutedEventArgs e)
    {
        string dest = DailyBackupFolderBox.Text.Trim();
        var (ok, backupPath, err) = BackupService.CreateFullBackup(
            _db.DatabasePath,
            PatientsFolderBox.Text.Trim(),
            Path.Combine(App.DataRoot, "Template"),
            dest);

        if (ok)
        {
            _db.SetSetting("LastDailyBackupDate", DateTime.Today.ToString("yyyy-MM-dd"));
            MessageBox.Show(this, $"הגיבוי נוצר בהצלחה:\n{backupPath}", "גיבוי יומי", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
        else
        {
            MessageBox.Show(this, err ?? "הגיבוי נכשל.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
    }

    private void RestoreBackupButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog
        {
            Title = "בחר תיקיית גיבוי לשחזור (SmartDocBackup_...)"
        };
        if (Directory.Exists(DailyBackupFolderBox.Text))
            dialog.InitialDirectory = DailyBackupFolderBox.Text;

        if (dialog.ShowDialog(this) != true) return;

        var confirm = MessageBox.Show(
            this,
            "האם לשחזר את מסד הנתונים והמסמכים מהגיבוי שנבחר?\nפעולה זו תחליף את הנתונים הנוכחיים.",
            "אישור שחזור גיבוי",
            MessageBoxButton.YesNo,
            MessageBoxImage.Warning,
            MessageBoxResult.No,
            MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

        if (confirm != MessageBoxResult.Yes) return;

        var (ok, err) = BackupService.RestoreFullBackup(
            dialog.FolderName,
            _db.DatabasePath,
            PatientsFolderBox.Text.Trim(),
            Path.Combine(App.DataRoot, "Template"));

        if (ok)
        {
            DidMigrate = true;
            MessageBox.Show(this, "השחזור הושלם בהצלחה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
        else
        {
            MessageBox.Show(this, err ?? "השחזור נכשל.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
    }

    private async void TestEmailButton_Click(object sender, RoutedEventArgs e)
    {
        TestEmailButton.IsEnabled = false;
        try
        {
            var settings = new EmailSettings
            {
                SmtpServer = SmtpServerBox.Text.Trim(),
                SmtpPort = int.TryParse(SmtpPortBox.Text, out int p) ? p : 587,
                SenderAddress = SmtpUserBox.Text.Trim(),
                AppPassword = SmtpPasswordBox.Password
            };

            var (ok, err) = await EmailService.SendTestEmailAsync(settings);
            MessageBox.Show(
                this,
                ok ? "מייל הבדיקה נשלח בהצלחה!" : (err ?? "שליחת מייל הבדיקה נכשלה."),
                "בדיקת דוא\"ל",
                MessageBoxButton.OK,
                ok ? MessageBoxImage.Information : MessageBoxImage.Error,
                MessageBoxResult.OK,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
        finally
        {
            TestEmailButton.IsEnabled = true;
        }
    }

    private void SetPasswordButton_Click(object sender, RoutedEventArgs e)
    {
        string pwd = NewPasswordBox.Password;
        if (pwd.Length < 4)
        {
            MessageBox.Show(this, "הסיסמה חייבת להכיל לפחות 4 תווים.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }
        if (pwd != ConfirmNewPasswordBox.Password)
        {
            MessageBox.Show(this, "הסיסמאות אינן תואמות.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        _db.SetSetting("AppPasswordHash", PasswordHasher.HashPassword(pwd));
        NewPasswordBox.Clear();
        ConfirmNewPasswordBox.Clear();
        UpdatePasswordStatus();
        MessageBox.Show(this, "הסיסמה נשמרה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
    }

    private void RemovePasswordButton_Click(object sender, RoutedEventArgs e)
    {
        _db.SetSetting("AppPasswordHash", string.Empty);
        UpdatePasswordStatus();
        MessageBox.Show(this, "הסיסמה הוסרה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
    }

    private void SaveButton_Click(object sender, RoutedEventArgs e)
    {
        if (!int.TryParse(SnapshotIntervalBox.Text, out int intervalMin) || intervalMin < 1) intervalMin = 2;
        if (!int.TryParse(SnapshotRetentionBox.Text, out int retentionDays) || retentionDays < 1) retentionDays = 30;
        if (!int.TryParse(SnapshotMaxPerDocBox.Text, out int maxSnaps) || maxSnaps < 1) maxSnaps = 20;
        if (!int.TryParse(SmtpPortBox.Text, out int smtpPort) || smtpPort < 1) smtpPort = 587;

        _db.SetSetting("PatientsFolder", PatientsFolderBox.Text.Trim());
        _db.SetSetting("PdfFolder", PdfFolderBox.Text.Trim());
        _db.SetSetting("BackupsFolder", BackupsFolderBox.Text.Trim());
        _db.SetSetting("DailyBackupFolder", DailyBackupFolderBox.Text.Trim());
        _db.SetSetting("DefaultTemplatePath", TemplatePathBox.Text.Trim());

        _db.SetSetting("SnapshotsFolder", SnapshotsFolderBox.Text.Trim());
        _db.SetSetting("SnapshotIntervalMinutes", intervalMin.ToString());
        _db.SetSetting("SnapshotRetentionDays", retentionDays.ToString());
        _db.SetSetting("SnapshotMaxPerPatient", maxSnaps.ToString());
        SetStartupEnabled(StartWithWindowsCheck.IsChecked == true);

        _db.SetSetting("SmtpServer", SmtpServerBox.Text.Trim());
        _db.SetSetting("SmtpPort", smtpPort.ToString());
        _db.SetSetting("SmtpUser", SmtpUserBox.Text.Trim());
        _db.SetSetting("SmtpPasswordEncrypted", DpapiProtector.Protect(SmtpPasswordBox.Password));
        _db.SetSetting("DefaultEmailBody", EmailTemplateBox.Text);

        _db.SetSetting("GoogleDriveFolderId", GoogleDriveFolderIdBox.Text.Trim());
        _db.SetSetting("GoogleServiceAccountPath", GoogleServiceAccountBox.Text.Trim());

        DialogResult = true;
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e) => DialogResult = false;

    private static bool IsStartupEnabled()
    {
        using var key = Registry.CurrentUser.OpenSubKey(StartupRunKey, false);
        return key?.GetValue(StartupAppName) is not null;
    }

    private static void SetStartupEnabled(bool enable)
    {
        using var key = Registry.CurrentUser.OpenSubKey(StartupRunKey, true);
        if (key is null) return;

        if (enable)
        {
            string? exe = Environment.ProcessPath;
            if (!string.IsNullOrEmpty(exe))
            {
                key.SetValue(StartupAppName, $"\"{exe}\" --tray");
            }
        }
        else
        {
            key.DeleteValue(StartupAppName, false);
        }
    }
}
