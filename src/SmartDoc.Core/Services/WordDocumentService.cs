using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using SmartDoc.Core.Models;

namespace SmartDoc.Core.Services;

public sealed class WordDocumentService
{
    public static readonly string[] RequiredFieldTags = ["id", "f_name", "l_name", "phone", "age"];

    private static readonly (string Tag, string Placeholder, string HebrewLabel)[] FieldDefinitions =
    [
        ("id", "{{id}}", "מספר זהות"),
        ("f_name", "{{f_name}}", "שם פרטי"),
        ("l_name", "{{l_name}}", "שם משפחה"),
        ("phone", "{{phone}}", "טלפון"),
        ("age", "{{age}}", "גיל")
    ];

    public string PatientsRoot { get; }
    public string BackupsRoot { get; }

    public WordDocumentService(string patientsRoot, string backupsRoot)
    {
        PatientsRoot = Path.GetFullPath(patientsRoot);
        BackupsRoot = Path.GetFullPath(backupsRoot);
        Directory.CreateDirectory(PatientsRoot);
        Directory.CreateDirectory(BackupsRoot);
    }

    public string BuildPatientDocumentPath(Patient patient)
    {
        string idPart = string.IsNullOrWhiteSpace(patient.IdNumber) ? $"P{patient.Id}" : patient.IdNumber.Trim();
        string baseName = SanitizeFileName($"{patient.FirstName.Trim()}_{patient.LastName.Trim()}_{idPart}");
        string folder = Path.Combine(PatientsRoot, baseName);
        return Path.Combine(folder, $"{baseName}.docx");
    }

    public (bool Success, string? FilePath, string? ErrorMessage) CreatePatientDocument(Patient patient, string templatePath)
    {
        if (!File.Exists(templatePath))
        {
            return (false, null, $"קובץ התבנית לא נמצא:\n{templatePath}");
        }

        string targetPath = BuildPatientDocumentPath(patient);
        if (File.Exists(targetPath))
        {
            return (false, targetPath, $"כבר קיים קובץ Word בנתיב זה. המערכת לא תדרוס קובץ קיים:\n{targetPath}");
        }

        string? dir = Path.GetDirectoryName(targetPath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        File.Copy(templatePath, targetPath, overwrite: false);

        var values = BuildFieldMap(patient);
        using (var doc = WordprocessingDocument.Open(targetPath, true))
        {
            ApplyFieldsToOpenDocument(doc, values, convertPlaceholdersToContentControls: true);
            doc.MainDocumentPart?.Document.Save();
        }

        return (true, targetPath, null);
    }

    public (bool Success, string? NewFilePath, string? ErrorMessage) UpdatePatientFields(Patient patient, string documentPath)
    {
        if (!File.Exists(documentPath))
        {
            return (false, null, $"קובץ המסמך לא נמצא:\n{documentPath}");
        }

        if (IsFileOpenOrLocked(documentPath))
        {
            return (false, null, "מסמך ה-Word פתוח כרגע.\nנא לסגור את המסמך ב-Word ולנסות שנית.");
        }

        SaveBackup(patient.Id, documentPath);

        var values = BuildFieldMap(patient);
        using (var doc = WordprocessingDocument.Open(documentPath, true))
        {
            ApplyFieldsToOpenDocument(doc, values, convertPlaceholdersToContentControls: true);
            doc.MainDocumentPart?.Document.Save();
        }

        string finalPath = documentPath;
        string expectedPath = BuildPatientDocumentPath(patient);
        if (!string.Equals(documentPath, expectedPath, StringComparison.OrdinalIgnoreCase) && !File.Exists(expectedPath))
        {
            string? newDir = Path.GetDirectoryName(expectedPath);
            if (!string.IsNullOrEmpty(newDir))
            {
                Directory.CreateDirectory(newDir);
            }

            File.Move(documentPath, expectedPath);
            finalPath = expectedPath;

            string? oldDir = Path.GetDirectoryName(documentPath);
            if (!string.IsNullOrEmpty(oldDir) && Directory.Exists(oldDir) && !Directory.EnumerateFileSystemEntries(oldDir).Any())
            {
                Directory.Delete(oldDir);
            }
        }

        return (true, finalPath, null);
    }

    public static List<string> ValidateTemplate(string templatePath)
    {
        var missing = new List<string>();
        if (!File.Exists(templatePath))
        {
            missing.AddRange(RequiredFieldTags);
            return missing;
        }

        using var doc = WordprocessingDocument.Open(templatePath, false);
        var root = doc.MainDocumentPart?.Document;
        if (root is null)
        {
            missing.AddRange(RequiredFieldTags);
            return missing;
        }

        var existingTags = root.Descendants<SdtElement>()
            .Select(s => s.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value)
            .Where(v => !string.IsNullOrWhiteSpace(v))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        string fullText = string.Concat(root.Descendants<Text>().Select(t => t.Text));

        foreach (var (tag, placeholder, _) in FieldDefinitions)
        {
            if (!existingTags.Contains(tag) && !fullText.Contains(placeholder, StringComparison.Ordinal))
            {
                missing.Add(placeholder);
            }
        }

        return missing;
    }

    public static bool IsFileOpenOrLocked(string filePath)
    {
        string? dir = Path.GetDirectoryName(filePath);
        string name = Path.GetFileName(filePath);
        if (!string.IsNullOrEmpty(dir) && name.Length > 2)
        {
            // Word creates a ~$ lock file (replacing first 1-2 chars depending on length)
            string lockExact = Path.Combine(dir, "~$" + name);
            string lockShort = Path.Combine(dir, "~$" + name[2..]);
            if (File.Exists(lockExact) || File.Exists(lockShort))
            {
                return true;
            }
        }

        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            return false;
        }
        catch (IOException)
        {
            return true;
        }
    }

    private void SaveBackup(long patientId, string documentPath)
    {
        string backupDir = Path.Combine(BackupsRoot, $"Patient_{patientId}");
        Directory.CreateDirectory(backupDir);

        string baseName = Path.GetFileNameWithoutExtension(documentPath);
        string timestamp = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
        string backupPath = Path.Combine(backupDir, $"{baseName}_backup_{timestamp}.docx");
        File.Copy(documentPath, backupPath, overwrite: true);
    }

    private static Dictionary<string, string> BuildFieldMap(Patient patient) => new(StringComparer.OrdinalIgnoreCase)
    {
        ["id"] = patient.IdNumber.Trim(),
        ["f_name"] = patient.FirstName.Trim(),
        ["l_name"] = patient.LastName.Trim(),
        ["phone"] = patient.Phone.Trim(),
        ["age"] = patient.Age?.ToString() ?? string.Empty
    };

    private static void ApplyFieldsToOpenDocument(
        WordprocessingDocument doc,
        Dictionary<string, string> values,
        bool convertPlaceholdersToContentControls)
    {
        var mainPart = doc.MainDocumentPart;
        if (mainPart?.Document.Body is null) return;

        var roots = new List<OpenXmlElement> { mainPart.Document.Body };
        roots.AddRange(mainPart.HeaderParts.Where(h => h.Header is not null).Select(h => (OpenXmlElement)h.Header!));
        roots.AddRange(mainPart.FooterParts.Where(f => f.Footer is not null).Select(f => (OpenXmlElement)f.Footer!));

        var updatedTags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // 1. Update existing Content Controls (w:sdt)
        foreach (var root in roots)
        {
            foreach (var sdt in root.Descendants<SdtElement>())
            {
                string? tag = sdt.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value;
                if (tag is not null && values.TryGetValue(tag, out string? newVal))
                {
                    SetSdtText(sdt, newVal);
                    updatedTags.Add(tag);
                }
            }
        }

        // 2. Replace {{placeholder}} tokens (and wrap them in Content Controls)
        if (convertPlaceholdersToContentControls)
        {
            foreach (var root in roots)
            {
                foreach (var para in root.Descendants<Paragraph>().ToList())
                {
                    foreach (var (tag, placeholder, label) in FieldDefinitions)
                    {
                        if (TryReplacePlaceholderWithSdt(para, placeholder, tag, label, values[tag]))
                        {
                            updatedTags.Add(tag);
                        }
                    }
                }
            }
        }

        // 3. Fallback for legacy migrated documents without Content Controls or {{placeholders}}:
        //    update ONLY matching label-value cells in the top header table, never doctor's notes.
        if (updatedTags.Count == 0)
        {
            var firstTable = mainPart.Document.Body.Descendants<Table>().FirstOrDefault();
            if (firstTable is not null)
            {
                UpdateLegacyHeaderTable(firstTable, values);
            }
        }
    }

    private static void SetSdtText(SdtElement sdt, string newValue)
    {
        OpenXmlCompositeElement? content = sdt switch
        {
            SdtRun r => r.SdtContentRun,
            SdtBlock b => b.SdtContentBlock,
            SdtCell c => c.SdtContentCell,
            _ => null
        };

        if (content is null) return;

        var firstText = content.Descendants<Text>().FirstOrDefault();
        if (firstText is not null)
        {
            firstText.Text = newValue;
            firstText.Space = SpaceProcessingModeValues.Preserve;
            foreach (var extra in content.Descendants<Text>().Skip(1).ToList())
            {
                extra.Text = string.Empty;
            }
            return;
        }

        var run = new Run(new Text(newValue) { Space = SpaceProcessingModeValues.Preserve });
        content.AppendChild(run);
    }

    private static bool TryReplacePlaceholderWithSdt(
        Paragraph para,
        string placeholder,
        string tag,
        string alias,
        string value)
    {
        string paraText = string.Concat(para.Descendants<Text>().Select(t => t.Text));
        if (!paraText.Contains(placeholder, StringComparison.Ordinal))
            return false;

        // Preserve run properties from the first run in the paragraph
        RunProperties? templateRpr = para.Descendants<Run>().FirstOrDefault()?.RunProperties?.CloneNode(true) as RunProperties;

        // Rebuild the paragraph runs cleanly if placeholder is present
        string newText = paraText.Replace(placeholder, string.Empty, StringComparison.Ordinal);

        // Remove existing runs (keep ParagraphProperties)
        foreach (var run in para.Elements<Run>().ToList())
        {
            run.Remove();
        }

        if (!string.IsNullOrEmpty(newText))
        {
            var prefixRun = new Run(new Text(newText) { Space = SpaceProcessingModeValues.Preserve });
            if (templateRpr is not null) prefixRun.RunProperties = templateRpr.CloneNode(true) as RunProperties;
            para.AppendChild(prefixRun);
        }

        var valueRun = new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
        if (templateRpr is not null) valueRun.RunProperties = templateRpr.CloneNode(true) as RunProperties;

        var sdt = new SdtRun(
            new SdtProperties(
                new SdtAlias { Val = alias },
                new Tag { Val = tag }
            ),
            new SdtContentRun(valueRun)
        );

        para.AppendChild(sdt);
        return true;
    }

    private static void UpdateLegacyHeaderTable(Table table, Dictionary<string, string> values)
    {
        foreach (var row in table.Elements<TableRow>())
        {
            var cells = row.Elements<TableCell>().ToList();
            for (int i = 0; i < cells.Count; i++)
            {
                string cellText = string.Concat(cells[i].Descendants<Text>().Select(t => t.Text)).Trim();
                foreach (var (tag, _, label) in FieldDefinitions)
                {
                    if (!cellText.Contains(label, StringComparison.Ordinal)) continue;

                    // Find the adjacent value cell in the same row
                    TableCell? valueCell = i + 1 < cells.Count ? cells[i + 1] : (i - 1 >= 0 ? cells[i - 1] : null);
                    if (valueCell is null) continue;

                    var para = valueCell.Elements<Paragraph>().FirstOrDefault();
                    if (para is null) continue;

                    RunProperties? rpr = para.Descendants<Run>().FirstOrDefault()?.RunProperties?.CloneNode(true) as RunProperties;
                    foreach (var r in para.Elements<Run>().ToList()) r.Remove();

                    var valueRun = new Run(new Text(values[tag]) { Space = SpaceProcessingModeValues.Preserve });
                    if (rpr is not null) valueRun.RunProperties = rpr;

                    para.AppendChild(new SdtRun(
                        new SdtProperties(new SdtAlias { Val = label }, new Tag { Val = tag }),
                        new SdtContentRun(valueRun)));
                }
            }
        }
    }

    private static string SanitizeFileName(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(c, '_');
        }
        return name;
    }
}
