using System.Globalization;
using System.Windows;
using System.Windows.Media;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;
using Brush = System.Windows.Media.Brush;
using Brushes = System.Windows.Media.Brushes;

namespace SmartDoc.App;

public partial class NewPatientsPreviewWindow : Window
{
    private static readonly string[] DateFormats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd"];

    private readonly SmartDocDatabase _db;
    private readonly WordDocumentService _wordService;
    private readonly List<PreviewPatientRow> _rows;

    public int AddedCount { get; private set; }

    public NewPatientsPreviewWindow(
        SmartDocDatabase db,
        WordDocumentService wordService,
        IEnumerable<AppointmentItem> newPatients)
    {
        InitializeComponent();
        _db = db;
        _wordService = wordService;

        _rows = newPatients
            .GroupBy(a => string.IsNullOrWhiteSpace(a.IdNumber)
                ? $"NOID|{a.FirstName.Trim()}|{a.LastName.Trim()}|{a.NormalizedPhone}"
                : $"ID|{a.IdNumber.Trim()}", StringComparer.OrdinalIgnoreCase)
            .Select(g =>
            {
                var first = g.First();
                bool hasId = !string.IsNullOrWhiteSpace(first.IdNumber);
                return new PreviewPatientRow
                {
                    IsSelected = hasId,
                    FirstName = first.FirstName.Trim(),
                    LastName = first.LastName.Trim(),
                    IdNumber = first.IdNumber.Trim(),
                    Phone = first.Phone.Trim()
                };
            })
            .ToList();

        PreviewGrid.ItemsSource = _rows;
        SummaryText.Text = $"סה\"כ {_rows.Count} מטופלים חדשים";
    }

    private void ImportSelectedButton_Click(object sender, RoutedEventArgs e)
    {
        var selected = _rows.Where(r => r.IsSelected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(this, "לא נבחרו מטופלים להוספה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        string templatePath = _db.GetSetting("DefaultTemplatePath") ?? string.Empty;
        var existingPatients = _db.SearchPatients();
        var existingIds = existingPatients
            .Where(p => !string.IsNullOrWhiteSpace(p.IdNumber))
            .Select(p => p.IdNumber.Trim())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        int added = 0;
        var errors = new List<string>();

        foreach (var row in selected)
        {
            DateOnly? birthdate = null;
            if (!string.IsNullOrWhiteSpace(row.BirthdateText))
            {
                if (!DateOnly.TryParseExact(row.BirthdateText.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsedDate))
                {
                    MessageBox.Show(
                        this,
                        $"תאריך הלידה של {row.FullName} אינו תקין ({row.BirthdateText}).\nיש להזין בפורמט dd/MM/yyyy.",
                        "שגיאה בתאריך לידה",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning,
                        MessageBoxResult.OK,
                        MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
                    return;
                }
                birthdate = parsedDate;
            }
            else
            {
                var confirmNoBday = MessageBox.Show(
                    this,
                    $"למטופל/ת {row.FullName} חסר תאריך לידה.\nהאם להוסיף בכל זאת (יסומן להשלמה מאוחרת)?",
                    "חסר תאריך לידה",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question,
                    MessageBoxResult.No,
                    MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

                if (confirmNoBday != MessageBoxResult.Yes)
                    continue;
            }

            if (string.IsNullOrWhiteSpace(row.IdNumber))
            {
                var confirmNoId = MessageBox.Show(
                    this,
                    $"למטופל/ת {row.FullName} אין מספר תעודת זהות.\nללא ת.ז. לא ניתן לוודא שאין כפילות במערכת.\nהאם להוסיף בכל זאת?",
                    "חסרה תעודת זהות",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Warning,
                    MessageBoxResult.No,
                    MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

                if (confirmNoId != MessageBoxResult.Yes)
                    continue;
            }
            else if (existingIds.Contains(row.IdNumber))
            {
                // Never create duplicates by ID number
                continue;
            }

            var patient = new Patient
            {
                IdNumber = row.IdNumber,
                FirstName = row.FirstName,
                LastName = row.LastName,
                Birthdate = birthdate,
                Phone = row.Phone,
                NeedsReview = birthdate is null,
                ReviewReason = birthdate is null ? "חסר תאריך לידה" : null
            };

            long newId = _db.AddPatient(patient);
            patient.Id = newId;
            if (!string.IsNullOrWhiteSpace(patient.IdNumber))
            {
                existingIds.Add(patient.IdNumber);
            }

            var (docOk, docPath, docErr) = _wordService.CreatePatientDocument(patient, templatePath);
            if (docOk && !string.IsNullOrWhiteSpace(docPath))
            {
                _db.UpsertDocument(newId, docPath);
            }
            else if (!string.IsNullOrWhiteSpace(docErr))
            {
                errors.Add($"{row.FullName}: {docErr}");
            }

            added++;
        }

        AddedCount = added;
        if (errors.Count > 0)
        {
            MessageBox.Show(
                this,
                $"נוספו {added} מטופלים, אך חלק ממסמכי ה-Word לא נוצרו:\n{string.Join("\n", errors)}",
                "אזהרה",
                MessageBoxButton.OK,
                MessageBoxImage.Warning,
                MessageBoxResult.OK,
                MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }

        DialogResult = added > 0;
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e) => DialogResult = false;

    private sealed class PreviewPatientRow
    {
        public bool IsSelected { get; set; }
        public string FirstName { get; init; } = string.Empty;
        public string LastName { get; init; } = string.Empty;
        public string IdNumber { get; init; } = string.Empty;
        public string Phone { get; init; } = string.Empty;
        public string BirthdateText { get; set; } = string.Empty;

        public string FullName => $"{FirstName} {LastName}".Trim();
        public string IdDisplay => string.IsNullOrWhiteSpace(IdNumber) ? "חסרה ת.ז." : IdNumber;
        public Brush BirthdateBackground => string.IsNullOrWhiteSpace(BirthdateText)
            ? new SolidColorBrush(System.Windows.Media.Color.FromRgb(254, 243, 199))
            : Brushes.White;

        public string NoteDisplay => string.IsNullOrWhiteSpace(IdNumber)
            ? "⚠ חסרה ת.ז. (יידרש אישור)"
            : "חסר תאריך לידה";
    }
}
