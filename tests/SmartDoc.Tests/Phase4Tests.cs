using SmartDoc.Core.Data;
using SmartDoc.Core.Services;
using Xunit;

namespace SmartDoc.Tests;

public class Phase4Tests : IDisposable
{
    private readonly string _tempRoot;
    private readonly SmartDocDatabase _db;
    private readonly WordDocumentService _wordService;
    private readonly MigrationService _migration;

    public Phase4Tests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"smartdoc_p4_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempRoot);
        _db = new SmartDocDatabase(Path.Combine(_tempRoot, "smartdoc.db"));
        _db.Initialize();
        _wordService = new WordDocumentService(
            Path.Combine(_tempRoot, "Patients"),
            Path.Combine(_tempRoot, "Backups"));
        _migration = new MigrationService(_db, _wordService);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempRoot))
        {
            try { Directory.Delete(_tempRoot, recursive: true); } catch { }
        }
    }

    [Fact]
    public void Migration_SampleOldFolder_ImportsAllAndIsIdempotent()
    {
        string sampleOldRoot = @"C:\dev\SmartDoc 2\smartDoc";
        if (!Directory.Exists(sampleOldRoot)) return;

        // 1. Dry Run
        var plan1 = _migration.AnalyzeOldFolder(sampleOldRoot);
        Assert.Equal(40, plan1.TotalOldPatients);
        Assert.Equal(41, plan1.TotalOldVisits);
        Assert.Equal(39, plan1.TotalDiskDocxFiles);
        Assert.Equal(40, plan1.NewPatientsToImport);
        Assert.Equal(0, plan1.AlreadyImportedPatients);
        Assert.True(plan1.FlaggedPatientsCount > 0);

        // 2. Execute Migration
        var res1 = _migration.ExecuteMigration(plan1);
        Assert.Equal(40, res1.ImportedPatients);
        Assert.Equal(0, res1.SkippedDuplicates);
        Assert.Equal(40, _db.SearchPatients().Count);

        // Verify a specific migrated patient (מוניקה נהל, 987654321)
        var monika = _db.FindByIdNumber("987654321");
        Assert.NotNull(monika);
        Assert.Equal("מוניקה", monika!.FirstName);
        Assert.Equal("נהל", monika.LastName);
        Assert.Equal(new DateOnly(1998, 1, 12), monika.Birthdate);
        var monikaDoc = _db.GetDocumentForPatient(monika.Id);
        Assert.NotNull(monikaDoc);
        Assert.True(File.Exists(monikaDoc!.FilePath));

        // 3. Run Migration a second time -> must create 0 duplicates
        var plan2 = _migration.AnalyzeOldFolder(sampleOldRoot);
        Assert.Equal(0, plan2.NewPatientsToImport);
        Assert.Equal(40, plan2.AlreadyImportedPatients);

        var res2 = _migration.ExecuteMigration(plan2);
        Assert.Equal(0, res2.ImportedPatients);
        Assert.Equal(40, res2.SkippedDuplicates);
        Assert.Equal(40, _db.SearchPatients().Count);
    }
}
