using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class MainWindow : Window
{
    private readonly SmartDocDatabase _db;
    private readonly WordDocumentService _wordService;
    private readonly SnapshotMonitorService _snapshotMonitor;
    private readonly AppointmentsView _appointmentsView;
    private readonly DispatcherTimer _inactivityTimer;
    private DateTime _lastActivityUtc = DateTime.UtcNow;
    private static readonly TimeSpan InactivityTimeout = TimeSpan.FromMinutes(15);

    public MainWindow(SmartDocDatabase db, WordDocumentService wordService, SnapshotMonitorService snapshotMonitor)
    {
        InitializeComponent();
        _db = db;
        _wordService = wordService;
        _snapshotMonitor = snapshotMonitor;
        _snapshotMonitor.StatusChanged += msg => Dispatcher.Invoke(() => StatusBarText.Text = msg);

        _appointmentsView = new AppointmentsView(_db, _wordService);
        _appointmentsView.NavigateToPatientRequested += patientId =>
        {
            ShowPatientsView(patientId);
        };
        _appointmentsView.PatientsImported += () => RefreshPatients();
        AppointmentsHost.Content = _appointmentsView;

        PreviewMouseMove += (_, _) => _lastActivityUtc = DateTime.UtcNow;
        PreviewKeyDown += (_, _) => _lastActivityUtc = DateTime.UtcNow;

        _inactivityTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(30) };
        _inactivityTimer.Tick += (_, _) =>
        {
            if (HasPasswordConfigured() && DateTime.UtcNow - _lastActivityUtc >= InactivityTimeout)
            {
                LockApplication();
            }
        };
        _inactivityTimer.Start();

        UpdateLockButtonVisibility();
        RefreshPatients();
    }

    private bool HasPasswordConfigured() =>
        !string.IsNullOrWhiteSpace(_db.GetSetting("AppPasswordHash"));

    private void UpdateLockButtonVisibility() =>
        LockButton.Visibility = HasPasswordConfigured() ? Visibility.Visible : Visibility.Collapsed;

    private void RefreshPatients(long? selectId = null)
    {
        string query = SearchBox.Text;
        bool onlyReview = NeedsReviewCheck.IsChecked == true;

        var patients = _db.SearchPatients(query, onlyReview);
        PatientsGrid.ItemsSource = patients;
        CountText.Text = $"נמצאו {patients.Count} מטופלים";

        if (selectId is not null)
        {
            PatientsGrid.SelectedItem = patients.FirstOrDefault(p => p.Id == selectId.Value);
        }

        UpdateDetailsPanel();
    }

    private void SearchBox_TextChanged(object sender, TextChangedEventArgs e) => RefreshPatients();

    private void NeedsReviewCheck_Changed(object sender, RoutedEventArgs e) => RefreshPatients();

    private void PatientsGrid_SelectionChanged(object sender, SelectionChangedEventArgs e) => UpdateDetailsPanel();

    private void PatientsGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (PatientsGrid.SelectedItem is Patient)
        {
            OpenOrCreateSelectedPatientDocument();
        }
    }

    private void AddPatientButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new PatientDialog { Owner = this };
        if (dialog.ShowDialog() == true)
        {
            long id = _db.AddPatient(dialog.ResultPatient);
            StatusBarText.Text = $"המטופל {dialog.ResultPatient.FullName} נוסף בהצלחה.";
            RefreshPatients(id);
        }
    }

    private void EditPatientButton_Click(object sender, RoutedEventArgs e) => EditSelectedPatient();

    private void EditSelectedPatient()
    {
        if (PatientsGrid.SelectedItem is not Patient selected) return;

        var existingDoc = _db.GetDocumentForPatient(selected.Id);
        if (existingDoc is not null && File.Exists(existingDoc.FilePath) && WordDocumentService.IsFileOpenOrLocked(existingDoc.FilePath))
        {
            MessageBox.Show(
                this,
                "מסמך ה-Word של מטופל זה פתוח כרגע.\nנא לסגור את המסמך ב-Word לפני עריכת הפרטים כדי שניתן יהיה לעדכן את השדות במסמך.",
                "מסמך פתוח",
                MessageBoxButton.OK,
                MessageBoxImage.Warning,
                MessageBoxResult.OK,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        var dialog = new PatientDialog(selected) { Owner = this };
        if (dialog.ShowDialog() == true)
        {
            _db.UpdatePatient(dialog.ResultPatient);
            if (existingDoc is not null && File.Exists(existingDoc.FilePath))
            {
                var (ok, newPath, err) = _wordService.UpdatePatientFields(dialog.ResultPatient, existingDoc.FilePath);
                if (!ok)
                {
                    MessageBox.Show(this, err ?? "עדכון המסמך נכשל.", "שגיאה בעדכון מסמך", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
                }
                else if (!string.IsNullOrWhiteSpace(newPath) && !string.Equals(newPath, existingDoc.FilePath, StringComparison.OrdinalIgnoreCase))
                {
                    _db.UpsertDocument(dialog.ResultPatient.Id, newPath);
                }
            }

            StatusBarText.Text = $"פרטי המטופל {dialog.ResultPatient.FullName} עודכנו.";
            RefreshPatients(selected.Id);
        }
    }

    private void OpenDocButton_Click(object sender, RoutedEventArgs e) => OpenOrCreateSelectedPatientDocument();

    private void OpenOrCreateSelectedPatientDocument()
    {
        if (PatientsGrid.SelectedItem is not Patient p) return;

        var existingDoc = _db.GetDocumentForPatient(p.Id);
        string? docPath = existingDoc?.FilePath;

        if (string.IsNullOrWhiteSpace(docPath) || !File.Exists(docPath))
        {
            string templatePath = _db.GetSetting("DefaultTemplatePath") ?? string.Empty;
            var (success, createdPath, error) = _wordService.CreatePatientDocument(p, templatePath);

            if (!success)
            {
                // If file already existed on disk at the expected path, link it instead of overwriting
                if (!string.IsNullOrWhiteSpace(createdPath) && File.Exists(createdPath))
                {
                    docPath = createdPath;
                    _db.UpsertDocument(p.Id, docPath);
                }
                else
                {
                    MessageBox.Show(this, error ?? "יצירת המסמך נכשלה.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
                    return;
                }
            }
            else
            {
                docPath = createdPath!;
                _db.UpsertDocument(p.Id, docPath);
                StatusBarText.Text = $"נוצר מסמך Word חדש עבור {p.FullName}.";
            }
        }

        try
        {
            Process.Start(new ProcessStartInfo(docPath) { UseShellExecute = true });
            UpdateDetailsPanel();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"לא ניתן לפתוח את המסמך ב-Word:\n{ex.Message}", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
    }

    private void UpdateDetailsPanel()
    {
        if (PatientsGrid.SelectedItem is not Patient p)
        {
            EmptySelectionText.Visibility = Visibility.Visible;
            DetailsPanel.Visibility = Visibility.Collapsed;
            return;
        }

        EmptySelectionText.Visibility = Visibility.Collapsed;
        DetailsPanel.Visibility = Visibility.Visible;

        DetailNameText.Text = p.FullName;
        DetailStatusText.Text = p.NeedsReview || p.Birthdate is null ? $"⚠ {p.StatusDisplay}" : "✓ כרטיס תקין";
        DetailStatusText.Foreground = p.NeedsReview || p.Birthdate is null
            ? System.Windows.Media.Brushes.DarkOrange
            : System.Windows.Media.Brushes.ForestGreen;

        DetailIdText.Text = string.IsNullOrWhiteSpace(p.IdNumber) ? "—" : p.IdNumber;
        DetailPhoneText.Text = string.IsNullOrWhiteSpace(p.Phone) ? "—" : p.Phone;
        DetailBirthdateText.Text = p.BirthdateDisplay;
        DetailAgeText.Text = p.AgeDisplay;

        var doc = _db.GetDocumentForPatient(p.Id);
        bool hasDoc = doc is not null && File.Exists(doc.FilePath);
        OpenDocButton.Content = hasDoc ? "פתח מסמך Word" : "צור ופתח מסמך Word";
        DetailDocPathText.Text = hasDoc ? $"מסמך: {doc!.FilePath}" : "טרם נוצר מסמך Word למטופל זה.";
    }

    private void LockButton_Click(object sender, RoutedEventArgs e)
    {
        if (!HasPasswordConfigured())
        {
            MessageBox.Show(
                this,
                "לא הוגדרה סיסמה לתוכנה. ניתן להגדיר סיסמה אופציונלית במסך ההגדרות (שלב 5).",
                "SmartDoc",
                MessageBoxButton.OK,
                MessageBoxImage.Information,
                MessageBoxResult.OK,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        LockApplication();
    }

    private void LockApplication()
    {
        _inactivityTimer.Stop();
        Hide();

        var login = new LoginWindow(_db);
        if (login.ShowDialog() == true)
        {
            _lastActivityUtc = DateTime.UtcNow;
            Show();
            _inactivityTimer.Start();
        }
        else
        {
            Application.Current.Shutdown();
        }
    }

    private void NavPatientsBtn_Click(object sender, RoutedEventArgs e) => ShowPatientsView();

    private void ShowPatientsView(long? selectPatientId = null)
    {
        MainPdfBrowser.Visibility = Visibility.Collapsed;
        AppointmentsHost.Visibility = Visibility.Collapsed;
        PatientsView.Visibility = Visibility.Visible;
        NavPatientsBtn.Background = new System.Windows.Media.SolidColorBrush((System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString("#184E77"));
        NavAppointmentsBtn.Background = System.Windows.Media.Brushes.Transparent;
        NavPdfsBtn.Background = System.Windows.Media.Brushes.Transparent;
        RefreshPatients(selectPatientId);
    }

    private void NavAppointmentsBtn_Click(object sender, RoutedEventArgs e)
    {
        PatientsView.Visibility = Visibility.Collapsed;
        MainPdfBrowser.Visibility = Visibility.Collapsed;
        AppointmentsHost.Visibility = Visibility.Visible;
        NavAppointmentsBtn.Background = new System.Windows.Media.SolidColorBrush((System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString("#184E77"));
        NavPatientsBtn.Background = System.Windows.Media.Brushes.Transparent;
        NavPdfsBtn.Background = System.Windows.Media.Brushes.Transparent;
        _appointmentsView.RefreshMatchingStatus();
    }

    private void NavPdfsBtn_Click(object sender, RoutedEventArgs e)
    {
        PatientsView.Visibility = Visibility.Collapsed;
        AppointmentsHost.Visibility = Visibility.Collapsed;
        MainPdfBrowser.Visibility = Visibility.Visible;
        NavPdfsBtn.Background = new System.Windows.Media.SolidColorBrush((System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString("#184E77"));
        NavPatientsBtn.Background = System.Windows.Media.Brushes.Transparent;
        NavAppointmentsBtn.Background = System.Windows.Media.Brushes.Transparent;

        string pdfFolder = _db.GetSetting("PdfFolder") ?? @"C:\dev\SmartDoc 2\patients";
        MainPdfBrowser.Configure(pdfFolder);
    }

    private void SendEmailButton_Click(object sender, RoutedEventArgs e)
    {
        if (PatientsGrid.SelectedItem is not Patient p) return;
        var doc = _db.GetDocumentForPatient(p.Id);
        if (doc is null || !File.Exists(doc.FilePath))
        {
            MessageBox.Show(this, "טרם נוצר מסמך Word למטופל זה.\nיש ליצור קודם מסמך Word לפני שליחה במייל.", "שליחת מייל", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        var win = new SendEmailWindow(_db, p, doc) { Owner = this };
        win.ShowDialog();
    }

    private void NavSettingsBtn_Click(object sender, RoutedEventArgs e)
    {
        var win = new SettingsWindow(_db, _wordService) { Owner = this };
        bool? saved = win.ShowDialog();
        UpdateLockButtonVisibility();
        if (saved == true)
        {
            string patientsRoot = _db.GetSetting("PatientsFolder") ?? Path.Combine(App.DataRoot, "Patients");
            string snapshotsRoot = _db.GetSetting("SnapshotsFolder") ?? Path.Combine(App.DataRoot, "Snapshots");
            int intervalMinutes = int.TryParse(_db.GetSetting("SnapshotIntervalMinutes"), out int m) && m > 0 ? m : 2;
            int retentionDays = int.TryParse(_db.GetSetting("SnapshotRetentionDays"), out int d) && d > 0 ? d : 30;
            int maxSnapshots = int.TryParse(_db.GetSetting("SnapshotMaxPerPatient"), out int mx) && mx > 0 ? mx : 20;

            _snapshotMonitor.UpdateConfiguration(
                patientsRoot,
                snapshotsRoot,
                TimeSpan.FromMinutes(intervalMinutes),
                retentionDays,
                maxSnapshots);

            StatusBarText.Text = "ההגדרות נשמרו.";
        }

        if (win.DidMigrate)
        {
            RefreshPatients();
            StatusBarText.Text = "הגדרות נשמרו וייבוא הנתונים הושלם.";
        }
    }

    private void SnapshotsButton_Click(object sender, RoutedEventArgs e)
    {
        if (PatientsGrid.SelectedItem is not Patient p) return;
        var doc = _db.GetDocumentForPatient(p.Id);
        if (doc is null)
        {
            MessageBox.Show(this, "טרם נוצר מסמך Word למטופל זה.", "גרסאות קודמות", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        var win = new SnapshotsWindow(_db, _snapshotMonitor, p, doc) { Owner = this };
        win.ShowDialog();
    }

    private void NavPlaceholder_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.Tag is string msg)
        {
            MessageBox.Show(this, msg, "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
    }

    private void FeaturePending_Click(object sender, RoutedEventArgs e) => NavPlaceholder_Click(sender, e);
}
