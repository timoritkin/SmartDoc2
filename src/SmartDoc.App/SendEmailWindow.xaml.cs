using System.IO;
using System.Windows;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Security;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class SendEmailWindow : Window
{
    private readonly SmartDocDatabase _db;
    private readonly EmailService _emailService;
    private readonly Patient _patient;
    private readonly PatientDocument _patientDoc;
    private readonly List<string> _extraPdfPaths = [];

    public SendEmailWindow(SmartDocDatabase db, Patient patient, PatientDocument patientDoc)
    {
        InitializeComponent();
        _db = db;
        _emailService = new EmailService(db);
        _patient = patient;
        _patientDoc = patientDoc;

        HeaderText.Text = $"שליחת מסמכים במייל — {patient.FullName}";
        SubjectBox.Text = $"מסמכים רפואיים - {patient.FullName}";
        string template = _db.GetSetting("DefaultEmailBody") ?? "שלום {שם פרטי} {שם משפחה},\nמצורפים המסמכים שלך.\nבברכה";
        BodyBox.Text = EmailService.FormatBody(template, patient);
        PatientDocText.Text = Path.GetFileName(patientDoc.FilePath);

        RefreshSizeSummary();
        LoadLogs();
    }

    private void LoadLogs()
    {
        LogsGrid.ItemsSource = _db.GetEmailLogsForPatient(_patient.Id)
            .Select(l => new
            {
                SentLocalDisplay = l.SentAt.ToLocalTime().ToString("dd/MM/yyyy HH:mm"),
                l.Recipient,
                l.AttachedFileNames,
                l.Status
            })
            .ToList();
    }

    private void AddPdfButton_Click(object sender, RoutedEventArgs e)
    {
        string pdfFolder = _db.GetSetting("PdfFolder") ?? @"C:\dev\SmartDoc 2\patients";
        var picker = new PdfPickerWindow(pdfFolder, _patient) { Owner = this };
        if (picker.ShowDialog() == true)
        {
            foreach (var item in picker.SelectedPdfs)
            {
                if (!_extraPdfPaths.Contains(item.FullPath, StringComparer.OrdinalIgnoreCase))
                {
                    _extraPdfPaths.Add(item.FullPath);
                }
            }
            RefreshExtraPdfsList();
        }
    }

    private void RemovePdfButton_Click(object sender, RoutedEventArgs e)
    {
        if (ExtraPdfsList.SelectedIndex >= 0 && ExtraPdfsList.SelectedIndex < _extraPdfPaths.Count)
        {
            _extraPdfPaths.RemoveAt(ExtraPdfsList.SelectedIndex);
            RefreshExtraPdfsList();
        }
    }

    private void RefreshExtraPdfsList()
    {
        ExtraPdfsList.ItemsSource = null;
        ExtraPdfsList.ItemsSource = _extraPdfPaths.Select(Path.GetFileName).ToList();
        RefreshSizeSummary();
    }

    private long CalculateTotalAttachmentBytes()
    {
        long total = File.Exists(_patientDoc.FilePath) ? new FileInfo(_patientDoc.FilePath).Length : 0;
        foreach (string p in _extraPdfPaths)
        {
            if (File.Exists(p)) total += new FileInfo(p).Length;
        }
        return total;
    }

    private void RefreshSizeSummary()
    {
        long totalBytes = CalculateTotalAttachmentBytes();
        double mb = totalBytes / (1024.0 * 1024.0);
        SizeWarningText.Text = totalBytes > EmailService.WarningAttachmentBytes
            ? $"⚠ גודל הקבצים ({mb:0.1} MB) גדול מהמומלץ לשליחה במייל!"
            : $"גודל משוער: {mb:0.1} MB";
        SizeWarningText.Foreground = totalBytes > EmailService.WarningAttachmentBytes
            ? System.Windows.Media.Brushes.DarkRed
            : System.Windows.Media.Brushes.SlateGray;
    }

    private async void SendButton_Click(object sender, RoutedEventArgs e)
    {
        string recipient = RecipientBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(recipient) || !recipient.Contains('@'))
        {
            MessageBox.Show(this, "נא להזין כתובת דוא\"ל תקינה.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Warning, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            return;
        }

        bool asPdf = SendAsPdfRadio.IsChecked == true;
        string docAttachmentName = asPdf
            ? Path.ChangeExtension(Path.GetFileName(_patientDoc.FilePath), ".pdf")
            : Path.GetFileName(_patientDoc.FilePath);

        var displayNames = new List<string> { docAttachmentName };
        displayNames.AddRange(_extraPdfPaths.Select(Path.GetFileName)!);

        long totalBytes = CalculateTotalAttachmentBytes();
        string sizeNote = totalBytes > EmailService.WarningAttachmentBytes
            ? $"\n\n⚠ אזהרה: גודל הקבצים ({totalBytes / (1024.0 * 1024.0):0.1} MB) גדול ועלול להידחות ע\"י שרת המייל."
            : string.Empty;

        var confirm = MessageBox.Show(
            this,
            $"האם לשלוח מייל עבור {_patient.FullName}?\n\nנמען: {recipient}\nקבצים מצורפים:\n• {string.Join("\n• ", displayNames)}{sizeNote}",
            "אישור שליחת מייל",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question,
            MessageBoxResult.Yes,
            MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);

        if (confirm != MessageBoxResult.Yes) return;

        SendButton.IsEnabled = false;
        string? tempPdfPath = null;
        try
        {
            var attachments = new List<string>();
            if (asPdf)
            {
                tempPdfPath = Path.Combine(Path.GetTempPath(), docAttachmentName);
                var (convOk, convErr) = await Task.Run(() => EmailService.ConvertDocxToPdf(_patientDoc.FilePath, tempPdfPath));
                if (!convOk)
                {
                    MessageBox.Show(this, convErr ?? "המרת המסמך ל-PDF נכשלה.", "שגיאה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
                    return;
                }
                attachments.Add(tempPdfPath);
            }
            else
            {
                attachments.Add(_patientDoc.FilePath);
            }

            attachments.AddRange(_extraPdfPaths);

            var settings = LoadEmailSettings();
            var (ok, err) = await _emailService.SendPatientEmailAsync(
                settings,
                _patient,
                recipient,
                SubjectBox.Text.Trim(),
                BodyBox.Text,
                attachments);

            LoadLogs();

            if (ok)
            {
                MessageBox.Show(this, "המייל נשלח בהצלחה!", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Information, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            }
            else
            {
                MessageBox.Show(this, err ?? "שליחת המייל נכשלה.", "שגיאה בשליחה", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            }
        }
        finally
        {
            SendButton.IsEnabled = true;
            if (tempPdfPath is not null && File.Exists(tempPdfPath))
            {
                try { File.Delete(tempPdfPath); } catch { }
            }
        }
    }

    private EmailSettings LoadEmailSettings()
    {
        string? encPass = _db.GetSetting("SmtpPasswordEncrypted");
        string password = string.Empty;
        if (!string.IsNullOrEmpty(encPass))
        {
            try { password = DpapiProtector.Unprotect(encPass); } catch { }
        }

        return new EmailSettings
        {
            SmtpServer = _db.GetSetting("SmtpServer") ?? string.Empty,
            SmtpPort = int.TryParse(_db.GetSetting("SmtpPort"), out int p) ? p : 587,
            SenderAddress = _db.GetSetting("SmtpUser") ?? string.Empty,
            AppPassword = password,
            DefaultBodyTemplate = _db.GetSetting("DefaultEmailBody") ?? string.Empty
        };
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e) => Close();
}
