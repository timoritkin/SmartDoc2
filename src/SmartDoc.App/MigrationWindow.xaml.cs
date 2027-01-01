using System.IO;
using System.Text;
using System.Windows;
using Microsoft.Win32;
using SmartDoc.Core.Data;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class MigrationWindow : Window
{
    private readonly MigrationService _migration;
    private MigrationPlan? _lastPlan;

    public bool DidImport { get; private set; }

    public MigrationWindow(SmartDocDatabase db, WordDocumentService wordService)
    {
        InitializeComponent();
        _migration = new MigrationService(db, wordService);

        string[] defaultCandidates =
        [
            @"C:\Users\SmartDoc",
            @"C:\Users\timur\SmartDoc",
            @"C:\dev\SmartDoc 2\smartDoc"
        ];
        OldFolderBox.Text = defaultCandidates.FirstOrDefault(Directory.Exists) ?? @"C:\Users\SmartDoc";
    }

    private void BrowseButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog
        {
            Title = "בחר את תיקיית SmartDoc הישנה"
        };
        if (Directory.Exists(OldFolderBox.Text))
        {
            dialog.InitialDirectory = OldFolderBox.Text;
        }

        if (dialog.ShowDialog(this) == true)
        {
            OldFolderBox.Text = dialog.FolderName;
            _lastPlan = null;
            ImportButton.IsEnabled = false;
        }
    }

    private void DryRunButton_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            _lastPlan = _migration.AnalyzeOldFolder(OldFolderBox.Text.Trim());
            ReportBox.Text = FormatPlanReport(_lastPlan);
            ImportButton.IsEnabled = _lastPlan.NewPatientsToImport > 0;
        }
        catch (Exception ex)
        {
            ImportButton.IsEnabled = false;
            MessageBox.Show(this, ex.Message, "שגיאה בבדיקת הנתונים", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
        }
    }

    private void ImportButton_Click(object sender, RoutedEventArgs e)
    {
        if (_lastPlan is null) return;

        var result = _migration.ExecuteMigration(_lastPlan);
        DidImport = result.ImportedPatients > 0;
        ImportButton.IsEnabled = false;

        var sb = new StringBuilder();
        sb.AppendLine("=== הייבוא הושלם ===");
        sb.AppendLine($"מטופלים שיוּבאו: {result.ImportedPatients}");
        sb.AppendLine($"כפילויות שדולגו: {result.SkippedDuplicates}");
        sb.AppendLine($"מסמכי Word שהועתקו: {result.CopiedDocuments}");
        sb.AppendLine($"רשומות שסומנו להשלמה: {result.FlaggedForReview}");

        if (result.Notes.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine("הערות לטיפול ידני:");
            foreach (var n in result.Notes) sb.AppendLine($"• {n}");
        }

        sb.AppendLine();
        sb.AppendLine("-------------------------------");
        sb.Append(ReportBox.Text);
        ReportBox.Text = sb.ToString();
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e) => Close();

    private static string FormatPlanReport(MigrationPlan p)
    {
        var sb = new StringBuilder();
        sb.AppendLine("=== תוצאות בדיקת ניסיון (Dry Run) ===");
        sb.AppendLine($"סה\"כ מטופלים במסד הישן: {p.TotalOldPatients}");
        sb.AppendLine($"סה\"כ ביקורים במסד הישן: {p.TotalOldVisits}");
        sb.AppendLine($"סה\"כ קבצי Word בתיקייה: {p.TotalDiskDocxFiles}");
        sb.AppendLine();
        sb.AppendLine($"מטופלים חדשים לייבוא: {p.NewPatientsToImport}");
        sb.AppendLine($"מטופלים שכבר קיימים במערכת (ידולגו): {p.AlreadyImportedPatients}");
        sb.AppendLine($"מטופלים שיסומנו להשלמה/בדיקה: {p.FlaggedPatientsCount}");

        AppendSection(sb, "מטופלים עם יותר מקובץ Word אחד (לא ימוזגו אוטומטית):", p.MultiFilePatients);
        AppendSection(sb, "קבצי Word שלא שויכו לאף מטופל:", p.UnmatchedDiskFiles);
        AppendSection(sb, "קבצים חסרים בדיסק עבור רשומות ביקור:", p.MissingFilesForVisits);
        AppendSection(sb, "אזהרות נתונים (ייובאו ויסומנו לבדיקה):", p.DataWarnings);

        return sb.ToString();
    }

    private static void AppendSection(StringBuilder sb, string title, List<string> items)
    {
        if (items.Count == 0) return;
        sb.AppendLine();
        sb.AppendLine($"{title} ({items.Count})");
        foreach (var item in items)
        {
            sb.AppendLine($"• {item}");
        }
    }
}
