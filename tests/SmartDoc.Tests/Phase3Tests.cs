using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;
using SmartDoc.Core.Utilities;
using Xunit;

namespace SmartDoc.Tests;

public class Phase3Tests : IDisposable
{
    private readonly string _tempRoot;
    private readonly WordDocumentService _service;
    private readonly string _templatePath;

    public Phase3Tests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"smartdoc_p3_{Guid.NewGuid():N}");
        _service = new WordDocumentService(
            Path.Combine(_tempRoot, "Patients"),
            Path.Combine(_tempRoot, "Backups"));

        _templatePath = Path.GetFullPath(@"C:\dev\SmartDoc 2\template\Clalit mushlam template.docx");
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempRoot))
        {
            try { Directory.Delete(_tempRoot, recursive: true); } catch { }
        }
    }

    [Fact]
    public void ValidateTemplate_SampleTemplateHasNoMissingFields()
    {
        var missing = WordDocumentService.ValidateTemplate(_templatePath);
        Assert.Empty(missing);
    }

    [Fact]
    public void CreateAndUpdatePatientDocument_PreservesDoctorTextAndCreatesBackup()
    {
        var patient = new Patient
        {
            Id = 42,
            IdNumber = "123456789",
            FirstName = "ישראל",
            LastName = "ישראלי",
            Birthdate = new DateOnly(1998, 1, 12),
            Phone = "0546885652"
        };

        var (ok, docPath, err) = _service.CreatePatientDocument(patient, _templatePath);
        Assert.True(ok, err);
        Assert.NotNull(docPath);
        Assert.True(File.Exists(docPath));
        Assert.EndsWith(Path.Combine("ישראל_ישראלי_123456789", "ישראל_ישראלי_123456789.docx"), docPath);

        // Creating again must refuse to overwrite
        var (ok2, _, err2) = _service.CreatePatientDocument(patient, _templatePath);
        Assert.False(ok2);
        Assert.NotNull(err2);

        // Verify content controls were created and populated
        string expectedAge = AgeCalculator.CalculateAge(patient.Birthdate)!.Value.ToString();
        using (var doc = WordprocessingDocument.Open(docPath, true))
        {
            var sdts = doc.MainDocumentPart!.Document.Body!.Descendants<SdtElement>().ToList();
            Assert.Equal(5, sdts.Count);
            Assert.Equal(expectedAge, GetSdtText(sdts, "age"));
            Assert.Equal("ישראל", GetSdtText(sdts, "f_name"));
            Assert.Equal("0546885652", GetSdtText(sdts, "phone"));

            // Simulate doctor typing clinical notes in the document body
            doc.MainDocumentPart.Document.Body.AppendChild(
                new Paragraph(new Run(new Text("הערת רופא חשובה שאסור לדרוס"))));
            doc.MainDocumentPart.Document.Save();
        }

        // Update patient name, phone, and birthdate
        patient.FirstName = "אנטון";
        patient.Phone = "0509998877";
        patient.Birthdate = new DateOnly(1990, 1, 1);
        string updatedExpectedAge = AgeCalculator.CalculateAge(patient.Birthdate)!.Value.ToString();

        var (updateOk, newDocPath, updateErr) = _service.UpdatePatientFields(patient, docPath);
        Assert.True(updateOk, updateErr);
        Assert.NotNull(newDocPath);
        Assert.EndsWith(Path.Combine("אנטון_ישראלי_123456789", "אנטון_ישראלי_123456789.docx"), newDocPath);
        Assert.True(File.Exists(newDocPath));
        Assert.False(File.Exists(docPath));

        // Verify backup was created
        string backupDir = Path.Combine(_tempRoot, "Backups", "Patient_42");
        Assert.True(Directory.Exists(backupDir));
        Assert.Single(Directory.GetFiles(backupDir, "*.docx"));

        // Verify fields updated AND doctor's note preserved
        using (var doc = WordprocessingDocument.Open(newDocPath, false))
        {
            var body = doc.MainDocumentPart!.Document.Body!;
            var sdts = body.Descendants<SdtElement>().ToList();
            Assert.Equal("אנטון", GetSdtText(sdts, "f_name"));
            Assert.Equal("0509998877", GetSdtText(sdts, "phone"));
            Assert.Equal(updatedExpectedAge, GetSdtText(sdts, "age"));

            string allText = string.Concat(body.Descendants<Text>().Select(t => t.Text));
            Assert.Contains("הערת רופא חשובה שאסור לדרוס", allText);
        }
    }

    private static string GetSdtText(List<SdtElement> sdts, string tag)
    {
        var sdt = sdts.First(s => s.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value == tag);
        return string.Concat(sdt.Descendants<Text>().Select(t => t.Text));
    }
}
