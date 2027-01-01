using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;

namespace SmartDoc.Core.Services;

public sealed class EmailSettings
{
    public string SmtpServer { get; init; } = string.Empty;
    public int SmtpPort { get; init; } = 587;
    public string SenderAddress { get; init; } = string.Empty;
    public string AppPassword { get; init; } = string.Empty;
    public string DefaultBodyTemplate { get; init; } = "שלום {שם פרטי} {שם משפחה},\nמצורפים המסמכים שלך.\nבברכה";
}

public sealed class EmailService
{
    public const long WarningAttachmentBytes = 20L * 1024 * 1024; // 20 MB

    private readonly SmartDocDatabase _db;

    public EmailService(SmartDocDatabase db)
    {
        _db = db;
    }

    public static string FormatBody(string template, Patient patient) =>
        template
            .Replace("{שם פרטי}", patient.FirstName.Trim(), StringComparison.Ordinal)
            .Replace("{שם משפחה}", patient.LastName.Trim(), StringComparison.Ordinal)
            .Replace("{שם מלא}", patient.FullName, StringComparison.Ordinal);

    [SupportedOSPlatform("windows")]
    public static (bool Success, string? ErrorMessage) ConvertDocxToPdf(string docxPath, string outputPdfPath)
    {
        if (!File.Exists(docxPath))
            return (false, $"קובץ ה-Word לא נמצא:\n{docxPath}");

        Type? wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType is null)
            return (false, "Microsoft Word אינו מותקן במחשב זה.");

        dynamic? wordApp = null;
        dynamic? doc = null;
        try
        {
            wordApp = Activator.CreateInstance(wordType);
            wordApp!.Visible = false;
            wordApp.DisplayAlerts = 0; // wdAlertsNone

            // Open ReadOnly so we don't disturb any state or lock unnecessarily
            doc = wordApp.Documents.Open(docxPath, ReadOnly: true, Visible: false);
            doc.ExportAsFixedFormat(outputPdfPath, 17); // 17 = wdExportFormatPDF
            return (true, null);
        }
        catch (Exception ex)
        {
            return (false, $"המרת מסמך ה-Word ל-PDF נכשלה:\n{ex.Message}");
        }
        finally
        {
            try { doc?.Close(SaveChanges: false); } catch { }
            try { if (doc is not null) Marshal.ReleaseComObject(doc); } catch { }
            try { wordApp?.Quit(SaveChanges: false); } catch { }
            try { if (wordApp is not null) Marshal.ReleaseComObject(wordApp); } catch { }
        }
    }

    public async Task<(bool Success, string? ErrorMessage)> SendPatientEmailAsync(
        EmailSettings settings,
        Patient patient,
        string recipientEmail,
        string subject,
        string body,
        IReadOnlyList<string> attachmentPaths)
    {
        string attachedNames = string.Join(", ", attachmentPaths.Select(Path.GetFileName));

        try
        {
            await SendCoreAsync(settings, recipientEmail, subject, body, attachmentPaths);
            _db.AddEmailLog(patient.Id, attachedNames, recipientEmail, "נשלח בהצלחה");
            return (true, null);
        }
        catch (Exception ex)
        {
            string errMsg = $"שליחת המייל נכשלה:\n{ex.Message}";
            _db.AddEmailLog(patient.Id, attachedNames, recipientEmail, $"נכשל: {ex.Message}");
            return (false, errMsg);
        }
    }

    public static async Task<(bool Success, string? ErrorMessage)> SendTestEmailAsync(EmailSettings settings)
    {
        try
        {
            await SendCoreAsync(
                settings,
                settings.SenderAddress,
                "בדיקת הגדרות דוא\"ל - SmartDoc",
                "זוהי הודעת בדיקה מתוכנת SmartDoc. הגדרות הדוא\"ל פועלות כשורה.",
                []);
            return (true, null);
        }
        catch (Exception ex)
        {
            return (false, $"שליחת מייל הבדיקה נכשלה:\n{ex.Message}");
        }
    }

    private static async Task SendCoreAsync(
        EmailSettings settings,
        string recipientEmail,
        string subject,
        string body,
        IReadOnlyList<string> attachmentPaths)
    {
        if (string.IsNullOrWhiteSpace(settings.SmtpServer))
            throw new InvalidOperationException("שרת SMTP אינו מוגדר בהגדרות.");
        if (string.IsNullOrWhiteSpace(settings.SenderAddress))
            throw new InvalidOperationException("כתובת המייל של הרופא אינה מוגדרת בהגדרות.");

        var message = new MimeMessage();
        message.From.Add(MailboxAddress.Parse(settings.SenderAddress.Trim()));
        message.To.Add(MailboxAddress.Parse(recipientEmail.Trim()));
        message.Subject = subject;

        var builder = new BodyBuilder { TextBody = body };
        foreach (string path in attachmentPaths)
        {
            if (File.Exists(path))
            {
                await builder.Attachments.AddAsync(path);
            }
        }
        message.Body = builder.ToMessageBody();

        using var client = new SmtpClient();
        await client.ConnectAsync(settings.SmtpServer.Trim(), settings.SmtpPort, SecureSocketOptions.Auto);
        if (!string.IsNullOrWhiteSpace(settings.AppPassword))
        {
            await client.AuthenticateAsync(settings.SenderAddress.Trim(), settings.AppPassword);
        }
        await client.SendAsync(message);
        await client.DisconnectAsync(true);
    }
}
