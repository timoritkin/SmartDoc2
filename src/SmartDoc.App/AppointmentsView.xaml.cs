using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Threading;
using Microsoft.Win32;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class AppointmentsView : UserControl
{
    private readonly SmartDocDatabase _db;
    private readonly WordDocumentService _wordService;
    private readonly AppointmentsService _appointmentsService;
    private readonly DispatcherTimer _midnightTimer;
    private readonly DispatcherTimer _drivePollTimer;
    private DateOnly _lastAutoRefreshDate = DateOnly.FromDateTime(DateTime.Today);
    private AppointmentsCache? _currentCache;
    private bool _isRefreshing;
    private bool _isPreviewOpen;

    public event Action<long>? NavigateToPatientRequested;
    public event Action? PatientsImported;

    public AppointmentsView(SmartDocDatabase db, WordDocumentService wordService)
    {
        InitializeComponent();
        _db = db;
        _wordService = wordService;
        _appointmentsService = new AppointmentsService(db, Path.Combine(App.DataRoot, "appointments_cache.json"));

        _midnightTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(1) };
        _midnightTimer.Tick += async (_, _) =>
        {
            var today = DateOnly.FromDateTime(DateTime.Today);
            if (today > _lastAutoRefreshDate)
            {
                _lastAutoRefreshDate = today;
                await RefreshFromGoogleDriveAsync(silentIfUnconfigured: true);
            }
        };
        _midnightTimer.Start();

        _drivePollTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(5) };
        _drivePollTimer.Tick += async (_, _) =>
        {
            await RefreshFromGoogleDriveAsync(silentIfUnconfigured: true);
        };
        _drivePollTimer.Start();

        LoadInitialCache();
    }

    public async void LoadInitialCache()
    {
        _currentCache = _appointmentsService.LoadCached();
        RenderAppointments();
        await RefreshFromGoogleDriveAsync(silentIfUnconfigured: true);
    }

    public async Task RefreshFromGoogleDriveAsync(bool silentIfUnconfigured = false)
    {
        if (_isRefreshing) return;

        string folderId = _db.GetSetting("GoogleDriveFolderId") ?? string.Empty;
        string jsonPath = _db.GetSetting("GoogleServiceAccountPath") ?? string.Empty;

        if (string.IsNullOrWhiteSpace(folderId) || string.IsNullOrWhiteSpace(jsonPath))
        {
            if (!silentIfUnconfigured)
            {
                MessageBox.Show(
                    Window.GetWindow(this),
                    "מזהה תיקיית Google Drive או קובץ מפתח Service Account אינם מוגדרים בהגדרות.\nניתן להגדיר אותם במסך ההגדרות תחת \"דוא\"ל ויומן\", או לטעון מקובץ Excel.",
                    "הגדרות יומן תורים חסרות",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information,
                    MessageBoxResult.OK,
                    MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            }
            return;
        }

        _isRefreshing = true;
        RefreshSheetButton.IsEnabled = false;
        try
        {
            var (ok, data, err, newlyImported) = await _appointmentsService.LoadFromGoogleDriveFolderAsync(jsonPath, folderId);
            if (ok && data is not null)
            {
                _currentCache = data;
                BannerBorder.Visibility = Visibility.Collapsed;
                RenderAppointments();

                var newPatients = newlyImported
                    .Where(a => a.MatchStatus == AppointmentMatchStatus.NewPatient)
                    .ToList();

                if (newPatients.Count > 0 && !_isPreviewOpen)
                {
                    ShowNewPatientsPreview(newPatients);
                }
            }
            else
            {
                BannerText.Text = $"לא ניתן לבדוק תורים מ-Google Drive — מוצגת הרשימה השמורה האחרונה.\n{err}";
                BannerBorder.Visibility = Visibility.Visible;
                RenderAppointments();
            }
        }
        finally
        {
            RefreshSheetButton.IsEnabled = true;
            _isRefreshing = false;
        }
    }

    private void ShowNewPatientsPreview(List<AppointmentItem> newPatients)
    {
        _isPreviewOpen = true;
        try
        {
            var owner = Window.GetWindow(this);
            var preview = new NewPatientsPreviewWindow(_db, _wordService, newPatients);
            if (owner is not null && owner.IsLoaded)
            {
                preview.Owner = owner;
            }

            if (preview.ShowDialog() == true && preview.AddedCount > 0)
            {
                RefreshMatchingStatus();
                PatientsImported?.Invoke();
            }
        }
        finally
        {
            _isPreviewOpen = false;
        }
    }

    public void RefreshMatchingStatus()
    {
        if (_currentCache is null) return;
        _appointmentsService.MatchWithDatabase(_currentCache.Items);
        RenderAppointments();
    }

    private void RenderAppointments()
    {
        if (_currentCache is null)
        {
            AppointmentsGrid.ItemsSource = null;
            LastLoadedText.Text = "טרם נטענו תורים";
            return;
        }

        LastLoadedText.Text = $"נטען לאחרונה: {_currentCache.LoadedAtUtc.ToLocalTime():dd/MM/yyyy HH:mm} ({_currentCache.SourceLabel})";

        var today = DateOnly.FromDateTime(DateTime.Today);
        bool showPast = ShowPastCheck.IsChecked == true;

        var filtered = _currentCache.Items
            .Where(a => showPast || a.Date >= today)
            .OrderBy(a => a.Date)
            .ThenBy(a => a.Time)
            .ToList();

        var view = CollectionViewSource.GetDefaultView(filtered);
        view.GroupDescriptions.Clear();
        view.GroupDescriptions.Add(new PropertyGroupDescription(nameof(AppointmentItem.DateHeading)));
        AppointmentsGrid.ItemsSource = view;
    }

    private async void RefreshSheetButton_Click(object sender, RoutedEventArgs e) =>
        await RefreshFromGoogleDriveAsync(silentIfUnconfigured: false);

    private void LoadExcelButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Filter = "Excel Files (*.xlsx)|*.xlsx",
            Title = "בחר קובץ תורים (Excel)"
        };
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;

        var (ok, data, err) = _appointmentsService.LoadFromExcel(dialog.FileName);
        if (!ok || data is null)
        {
            MessageBox.Show(Window.GetWindow(this), err ?? "טעינת הקובץ נכשלה.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        _currentCache = data;
        BannerBorder.Visibility = Visibility.Collapsed;
        RenderAppointments();
    }

    private void ShowPastCheck_Changed(object sender, RoutedEventArgs e) => RenderAppointments();

    private void AppointmentsGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (AppointmentsGrid.SelectedItem is AppointmentItem item)
        {
            HandleAppointmentSelection(item);
        }
    }

    private void OpenAppointmentButton_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.DataContext is AppointmentItem item)
        {
            HandleAppointmentSelection(item);
        }
    }

    private void HandleAppointmentSelection(AppointmentItem item)
    {
        _appointmentsService.MatchWithDatabase([item]);

        if (item.MatchStatus == AppointmentMatchStatus.ExistingExact && item.MatchedPatientId is not null)
        {
            var res = MessageBox.Show(
                Window.GetWindow(this),
                $"המטופל כבר קיים במערכת ({item.MatchedPatientName}).\nהאם לפתוח את כרטיס המטופל?",
                "מטופל קיים במערכת",
                MessageBoxButton.YesNo,
                MessageBoxImage.Information,
                MessageBoxResult.Yes,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

            if (res == MessageBoxResult.Yes)
            {
                NavigateToPatientRequested?.Invoke(item.MatchedPatientId.Value);
            }
            return;
        }

        if (item.MatchStatus == AppointmentMatchStatus.UncertainPhoneMatch && item.MatchedPatientId is not null)
        {
            var choice = MessageBox.Show(
                Window.GetWindow(this),
                $"נמצא מטופל קיים עם אותו מספר טלפון אך שם שונה:\n" +
                $"• ביומן: {item.FullName} (ת.ז. {item.IdNumber})\n" +
                $"• במערכת: {item.MatchedPatientName}\n\n" +
                $"לחץ 'כן' כדי לפתוח את כרטיס המטופל הקיים ({item.MatchedPatientName}),\n" +
                $"או 'לא' כדי ליצור מטופל חדש עבור {item.FullName}.",
                "התאמה לא ודאית",
                MessageBoxButton.YesNoCancel,
                MessageBoxImage.Question,
                MessageBoxResult.Cancel,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

            if (choice == MessageBoxResult.Yes)
            {
                NavigateToPatientRequested?.Invoke(item.MatchedPatientId.Value);
                return;
            }
            if (choice != MessageBoxResult.No)
            {
                return;
            }
        }

        if (string.IsNullOrWhiteSpace(item.IdNumber))
        {
            var confirmNoId = MessageBox.Show(
                Window.GetWindow(this),
                $"למטופל/ת {item.FullName} אין מספר תעודת זהות.\nללא ת.ז. לא ניתן לוודא שאין כפילות במערכת.\nהאם להוסיף בכל זאת?",
                "חסרה תעודת זהות",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning,
                MessageBoxResult.No,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

            if (confirmNoId != MessageBoxResult.Yes)
                return;
        }

        // New patient: pre-fill from sheet with highlighted required Birthdate
        var prefilled = new Patient
        {
            IdNumber = item.IdNumber,
            FirstName = item.FirstName,
            LastName = item.LastName,
            Phone = item.Phone,
            Birthdate = null
        };

        var dialog = new PatientDialog(prefilled, isNewFromAppointment: true) { Owner = Window.GetWindow(this) };
        if (dialog.ShowDialog() == true)
        {
            if (!string.IsNullOrWhiteSpace(dialog.ResultPatient.IdNumber))
            {
                var existing = _db.SearchPatients(dialog.ResultPatient.IdNumber.Trim())
                    .FirstOrDefault(p => string.Equals(p.IdNumber.Trim(), dialog.ResultPatient.IdNumber.Trim(), StringComparison.OrdinalIgnoreCase));
                if (existing is not null)
                {
                    MessageBox.Show(
                        Window.GetWindow(this),
                        $"מטופל עם ת.ז. {existing.IdNumber} כבר קיים במערכת ({existing.FullName}). נפתח הכרטיס הקיים.",
                        "מניעת כפילות",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information,
                        MessageBoxResult.OK,
                        MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
                    RefreshMatchingStatus();
                    NavigateToPatientRequested?.Invoke(existing.Id);
                    return;
                }
            }

            long newId = _db.AddPatient(dialog.ResultPatient);
            dialog.ResultPatient.Id = newId;

            string templatePath = _db.GetSetting("DefaultTemplatePath") ?? string.Empty;
            var (docOk, docPath, docErr) = _wordService.CreatePatientDocument(dialog.ResultPatient, templatePath);
            if (docOk && !string.IsNullOrWhiteSpace(docPath))
            {
                _db.UpsertDocument(newId, docPath);
            }
            else if (!string.IsNullOrWhiteSpace(docErr))
            {
                MessageBox.Show(Window.GetWindow(this), $"המטופל נוסף, אך יצירת מסמך ה-Word נכשלה:\n{docErr}", "אזהרה", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            }

            RefreshMatchingStatus();
            NavigateToPatientRequested?.Invoke(newId);
        }
    }
}
