using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;
using Xunit;

namespace SmartDoc.Tests;

public class Phase7Tests : IDisposable
{
    private readonly string _tempRoot;
    private readonly SmartDocDatabase _db;
    private readonly AppointmentsService _appointments;

    public Phase7Tests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"smartdoc_p7_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempRoot);
        _db = new SmartDocDatabase(Path.Combine(_tempRoot, "smartdoc.db"));
        _db.Initialize();
        _appointments = new AppointmentsService(_db, Path.Combine(_tempRoot, "appointments_cache.json"));
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempRoot))
        {
            try { Directory.Delete(_tempRoot, recursive: true); } catch { }
        }
    }

    [Fact]
    public void AppointmentsService_ParsesSampleAgendaExcelAndCaches()
    {
        string sampleExcel = @"C:\dev\SmartDoc 2\Agenda_2026-12-24T19_57_14.xlsx";
        if (!File.Exists(sampleExcel)) return;

        var (ok, cache, err) = _appointments.LoadFromExcel(sampleExcel);
        Assert.True(ok, err);
        Assert.NotNull(cache);
        Assert.Single(cache!.Items);

        var item = cache.Items[0];
        Assert.Equal(new DateOnly(2026, 12, 25), item.Date);
        Assert.Equal(new TimeOnly(8, 0), item.Time);
        Assert.Equal("ישראל", item.FirstName);
        Assert.Equal("ישראלי", item.LastName);
        Assert.Equal("0546885652", item.NormalizedPhone);
        Assert.Equal(AppointmentMatchStatus.NewPatient, item.MatchStatus);

        // Offline cache must load cleanly
        var cached = _appointments.LoadCached();
        Assert.NotNull(cached);
        Assert.Single(cached!.Items);
    }

    [Fact]
    public void AppointmentsService_DetectsMissingColumnAndUncertainPhoneMatch()
    {
        // Missing 'ת.ז.' column
        var badRows = new List<List<string>>
        {
            new() { "תאריך", "שעה", "שם פרטי", "שם משפחה", "מספר טלפון ראשי" },
            new() { "25/12/2026", "09:00", "אורי", "לוי", "0501234567" }
        };
        AppointmentsService.ParseRows(badRows, out string? err);
        Assert.NotNull(err);
        Assert.Contains("ת.ז.", err);

        // Uncertain phone match: same normalized phone, different name (family member)
        _db.AddPatient(new Patient
        {
            IdNumber = "111222333",
            FirstName = "רחל",
            LastName = "לוי",
            Birthdate = new DateOnly(1980, 1, 1),
            Phone = "050-1234567"
        });

        var items = new List<AppointmentItem>
        {
            new()
            {
                Date = new DateOnly(2026, 12, 25),
                Time = new TimeOnly(9, 30),
                FirstName = "אורי",
                LastName = "לוי",
                IdNumber = "",
                Phone = "972-50-1234567"
            }
        };

        _appointments.MatchWithDatabase(items);
        Assert.Equal(AppointmentMatchStatus.UncertainPhoneMatch, items[0].MatchStatus);
        Assert.Equal("רחל לוי", items[0].MatchedPatientName);
    }

    [Fact]
    public async Task AppointmentsService_ValidatesKeyAndTracksDriveImportState()
    {
        // Missing key file
        Assert.False(AppointmentsService.ValidateServiceAccountKey(Path.Combine(_tempRoot, "missing.json"), out string? missingErr));
        Assert.Contains("לא נמצא", missingErr);

        // Invalid JSON key file
        string badJsonPath = Path.Combine(_tempRoot, "bad.json");
        File.WriteAllText(badJsonPath, "{ not valid json");
        Assert.False(AppointmentsService.ValidateServiceAccountKey(badJsonPath, out string? badErr));
        Assert.Contains("אינו תקין", badErr);

        // Valid structure (dummy non-secret test values)
        string validJsonPath = Path.Combine(_tempRoot, "sa.json");
        File.WriteAllText(validJsonPath, """{"type":"service_account","client_email":"test@example.iam.gserviceaccount.com","private_key":"DUMMY"}""");
        Assert.True(AppointmentsService.ValidateServiceAccountKey(validJsonPath, out string? okErr));
        Assert.Null(okErr);

        // Empty folder ID returns clear Hebrew error
        var (ok, _, folderErr, _) = await _appointments.LoadFromGoogleDriveFolderAsync(validJsonPath, "");
        Assert.False(ok);
        Assert.Contains("מזהה תיקיית Google Drive", folderErr);

        // Drive state roundtrip
        var state = new DriveImportState();
        state.Files["file-1"] = new DriveImportedFileState
        {
            FileId = "file-1",
            FileName = "Agenda.xlsx",
            Md5Checksum = "abc123",
            ImportedAtUtc = DateTime.UtcNow
        };
        _appointments.SaveDriveState(state);
        var loaded = _appointments.LoadDriveState();
        Assert.True(loaded.Files.ContainsKey("file-1"));
        Assert.Equal("Agenda.xlsx", loaded.Files["file-1"].FileName);
    }

    [Fact]
    public void AppointmentsService_ReadsExcelFromStream()
    {
        string sampleExcel = @"C:\dev\SmartDoc 2\Agenda_2026-12-24T19_57_14.xlsx";
        if (!File.Exists(sampleExcel)) return;

        using var ms = new MemoryStream(File.ReadAllBytes(sampleExcel));
        var rows = AppointmentsService.ReadExcelRows(ms);
        var items = AppointmentsService.ParseRows(rows, out string? err);
        Assert.Null(err);
        Assert.Single(items);
        Assert.Equal("ישראל", items[0].FirstName);
    }

    [Fact]
    public void AppointmentsService_ParsesAgendaSmartDocExcelWithSerialDatesAndTimes()
    {
        string agendaExcel = @"C:\dev\SmartDoc 2\Agenda SmartDoc.xlsx";
        if (!File.Exists(agendaExcel)) return;

        var (ok, cache, err) = _appointments.LoadFromExcel(agendaExcel);
        Assert.True(ok, err);
        Assert.NotNull(cache);
        Assert.Equal(14, cache!.Items.Count);

        var first = cache.Items[0];
        Assert.Equal(new DateOnly(2027, 1, 8), first.Date);
        Assert.Equal(new TimeOnly(8, 0), first.Time);
        Assert.Equal("ג'ים", first.FirstName);
        Assert.Equal("געסוס", first.LastName);
        Assert.Equal("66355561", first.IdNumber);
        Assert.Equal("0546666629", first.NormalizedPhone);
        Assert.Equal("פיזי", first.VisitType);

        var last = cache.Items[^1];
        Assert.Equal(new DateOnly(2027, 2, 5), last.Date);
        Assert.Equal(new TimeOnly(11, 0), last.Time);
        Assert.Equal("נועה", last.FirstName);
        Assert.Equal("כהן", last.LastName);
        Assert.Equal("316076066", last.IdNumber);
    }

    [Fact]
    public void AppointmentsService_ExtractsDriveIdsAndMatchesLeadingZeroIdsAndCancelledStatus()
    {
        Assert.Equal(
            "1r9rKxpF-IyUMQnW0JDh319a4iLp_B1OEbkSDCdIPUHw",
            AppointmentsService.ExtractGoogleDriveId("https://drive.google.com/open?id=1r9rKxpF-IyUMQnW0JDh319a4iLp_B1OEbkSDCdIPUHw&usp=drive_copy"));
        Assert.Equal(
            "1r9rKxpF-IyUMQnW0JDh319a4iLp_B1OEbkSDCdIPUHw",
            AppointmentsService.ExtractGoogleDriveId("https://docs.google.com/spreadsheets/d/1r9rKxpF-IyUMQnW0JDh319a4iLp_B1OEbkSDCdIPUHw/edit?gid=0#gid=0"));
        Assert.Equal(
            "1AbCdEfGhIj",
            AppointmentsService.ExtractGoogleDriveId("https://drive.google.com/drive/folders/1AbCdEfGhIj?usp=sharing"));
        Assert.Equal(
            "1AbCdEfGhIj",
            AppointmentsService.ExtractGoogleDriveId("  1AbCdEfGhIj  "));

        // Leading-zero ID match
        _db.AddPatient(new Patient
        {
            IdNumber = "005083183",
            FirstName = "חנה",
            LastName = "לוי",
            Birthdate = new DateOnly(1975, 5, 5),
            Phone = "0525775366"
        });

        var rows = new List<List<string>>
        {
            new() { "תאריך", "שעה", "שם פרטי", "שם משפחה", "ת.ז.", "מספר טלפון ראשי", "תאריך ביטול", "סטטוס" },
            new() { "22/01/2027", "10:00", "חנה", "לוי", "5083183", "0525775366", "", "4" },
            new() { "22/01/2027", "10:30", "דן", "כהן", "123456789", "0501112222", "", "בוטל" }
        };

        var parsed = AppointmentsService.ParseRows(rows, out string? err);
        Assert.Null(err);
        Assert.Single(parsed);

        _appointments.MatchWithDatabase(parsed);
        Assert.Equal(AppointmentMatchStatus.ExistingExact, parsed[0].MatchStatus);
    }
}
