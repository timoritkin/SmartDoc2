using System.Diagnostics;
using System.IO;
using System.Windows;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class SnapshotsWindow : Window
{
    private readonly SmartDocDatabase _db;
    private readonly SnapshotMonitorService _monitor;
    private readonly Patient _patient;
    private readonly PatientDocument _document;

    public SnapshotsWindow(SmartDocDatabase db, SnapshotMonitorService monitor, Patient patient, PatientDocument document)
    {
        InitializeComponent();
        _db = db;
        _monitor = monitor;
        _patient = patient;
        _document = document;

        HeaderText.Text = $"גרסאות קודמות — {patient.FullName}";
        LoadSnapshots();
    }

    private void LoadSnapshots()
    {
        var items = _db.GetSnapshotsForDocument(_document.Id)
            .Where(s => File.Exists(s.FilePath))
            .Select(s => new SnapshotRow(s))
            .ToList();
        SnapshotsGrid.ItemsSource = items;
    }

    private void ViewButton_Click(object sender, RoutedEventArgs e)
    {
        if (SnapshotsGrid.SelectedItem is not SnapshotRow row)
        {
            MessageBox.Show(this, "נא לבחור גרסה מהרשימה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        Process.Start(new ProcessStartInfo(row.Snapshot.FilePath) { UseShellExecute = true });
    }

    private void RestoreButton_Click(object sender, RoutedEventArgs e)
    {
        if (SnapshotsGrid.SelectedItem is not SnapshotRow row)
        {
            MessageBox.Show(this, "נא לבחור גרסה מהרשימה.", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        var confirm = MessageBox.Show(
            this,
            $"האם לשחזר את הגרסה מתאריך {row.CreatedLocalDisplay}?\nהמסמך הנוכחי יישמר בגיבוי לפני ההחלפה.",
            "אישור שחזור גרסה",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question,
            MessageBoxResult.No,
            MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

        if (confirm != MessageBoxResult.Yes) return;

        var (ok, err) = _monitor.RestoreSnapshot(_document.Id, row.Snapshot.FilePath, _document.FilePath);
        if (!ok)
        {
            MessageBox.Show(this, err ?? "השחזור נכשל.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        LoadSnapshots();

        var openNow = MessageBox.Show(
            this,
            "הגרסה שוחזרה בהצלחה לתיקיית המטופל הראשית.\nהאם לפתוח את המסמך ב-Word להמשך עבודה?",
            "שחזור הושלם",
            MessageBoxButton.YesNo,
            MessageBoxImage.Information,
            MessageBoxResult.Yes,
            MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

        if (openNow == MessageBoxResult.Yes)
        {
            Process.Start(new ProcessStartInfo(_document.FilePath) { UseShellExecute = true });
        }
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e) => Close();

    private sealed class SnapshotRow(DocumentSnapshot snapshot)
    {
        public DocumentSnapshot Snapshot { get; } = snapshot;
        public string CreatedLocalDisplay => Snapshot.CreatedAt.ToLocalTime().ToString("dd/MM/yyyy HH:mm:ss");
        public string FileName => Path.GetFileName(Snapshot.FilePath);
        public string SizeDisplay => File.Exists(Snapshot.FilePath)
            ? $"{new FileInfo(Snapshot.FilePath).Length / 1024.0:0} KB"
            : "—";
    }
}
