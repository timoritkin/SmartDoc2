using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;
using Xunit;

namespace SmartDoc.Tests;

public class Phase6Tests : IDisposable
{
    private readonly string _tempRoot;
    private readonly SmartDocDatabase _db;

    public Phase6Tests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"smartdoc_p6_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempRoot);
        _db = new SmartDocDatabase(Path.Combine(_tempRoot, "smartdoc.db"));
        _db.Initialize();
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempRoot))
        {
            try { Directory.Delete(_tempRoot, recursive: true); } catch { }
        }
    }

    [Fact]
    public void PdfFolderService_MissingFolder_ReturnsClearError()
    {
        var (ok, files, err) = PdfFolderService.ListPdfs(Path.Combine(_tempRoot, "does_not_exist"));
        Assert.False(ok);
        Assert.Empty(files);
        Assert.NotNull(err);
    }

    [Fact]
    public void PdfFolderService_PrioritizesPatientMatchAndSortsNewestFirst()
    {
        string samplePdfs = @"C:\dev\SmartDoc 2\patients";
        if (!Directory.Exists(samplePdfs)) return;

        var patient = new Patient
        {
            IdNumber = "038614327", // note leading zero vs 38614327 in filename
            FirstName = "אירן",
            LastName = "מזרחי"
        };

        var (ok, files, err) = PdfFolderService.ListPdfs(samplePdfs, prioritizeForPatient: patient);
        Assert.True(ok, err);
        Assert.Equal(5, files.Count);
        Assert.True(files[0].IsPatientMatch);
        Assert.Contains("38614327", files[0].FileName);

        // Remaining non-matched files must be sorted newest modified first
        var nonMatches = files.Skip(1).ToList();
        for (int i = 1; i < nonMatches.Count; i++)
        {
            Assert.True(nonMatches[i - 1].LastModified >= nonMatches[i].LastModified);
        }
    }

    [Fact]
    public void EmailService_FormatsHebrewTemplateAndLogsToDb()
    {
        var p = new Patient { FirstName = "דנה", LastName = "כהן" };
        string formatted = EmailService.FormatBody("שלום {שם פרטי} {שם משפחה},\nמצורפים המסמכים שלך.", p);
        Assert.Equal("שלום דנה כהן,\nמצורפים המסמכים שלך.", formatted);

        long pid = _db.AddPatient(new Patient
        {
            IdNumber = "123123123",
            FirstName = "דנה",
            LastName = "כהן",
            Birthdate = new DateOnly(1992, 4, 5),
            Phone = "0501234567"
        });

        _db.AddEmailLog(pid, "דנה_כהן.pdf, spirometry.pdf", "dana@example.com", "נשלח בהצלחה");
        var logs = _db.GetEmailLogsForPatient(pid);
        Assert.Single(logs);
        Assert.Equal("dana@example.com", logs[0].Recipient);
        Assert.Equal("נשלח בהצלחה", logs[0].Status);
    }
}
