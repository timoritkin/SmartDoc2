using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Security;
using SmartDoc.Core.Services;
using Xunit;

namespace SmartDoc.Tests;

public class Phase5Tests : IDisposable
{
    private readonly string _tempRoot;
    private readonly SmartDocDatabase _db;

    public Phase5Tests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), $"smartdoc_p5_{Guid.NewGuid():N}");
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
    public void DpapiProtector_RoundTripsSecret()
    {
        string secret = "abcd-efgh-ijkl-mnop";
        string encrypted = DpapiProtector.Protect(secret);
        Assert.NotEqual(secret, encrypted);
        Assert.Equal(secret, DpapiProtector.Unprotect(encrypted));
    }

    [Fact]
    public void SnapshotMonitor_PrunesOverCapAndRestoresWithSafetyBackup()
    {
        string patientsRoot = Path.Combine(_tempRoot, "Patients");
        string snapshotsRoot = Path.Combine(_tempRoot, "Snapshots");
        Directory.CreateDirectory(patientsRoot);
        Directory.CreateDirectory(snapshotsRoot);

        long pId = _db.AddPatient(new Patient
        {
            IdNumber = "111222333",
            FirstName = "יעל",
            LastName = "לוי",
            Birthdate = new DateOnly(1985, 3, 15),
            Phone = "0501234567"
        });

        string mainDocPath = Path.Combine(patientsRoot, "main.docx");
        File.WriteAllText(mainDocPath, "CURRENT_VERSION");
        var doc = _db.UpsertDocument(pId, mainDocPath);

        using var monitor = new SnapshotMonitorService(
            _db,
            patientsRoot,
            snapshotsRoot,
            TimeSpan.FromMinutes(2),
            retentionDays: 30,
            maxSnapshotsPerPatient: 3);

        string docSnapDir = Path.Combine(snapshotsRoot, $"Doc_{doc.Id}");
        Directory.CreateDirectory(docSnapDir);

        var snapPaths = new List<string>();
        for (int i = 1; i <= 5; i++)
        {
            string sp = Path.Combine(docSnapDir, $"snap_{i}.docx");
            File.WriteAllText(sp, $"VERSION_{i}");
            _db.AddSnapshot(doc.Id, sp);
            snapPaths.Add(sp);
            Thread.Sleep(15);
        }

        monitor.PruneSnapshotsForDocument(doc.Id);

        var remaining = _db.GetSnapshotsForDocument(doc.Id);
        Assert.Equal(3, remaining.Count);
        Assert.False(File.Exists(snapPaths[0]));
        Assert.False(File.Exists(snapPaths[1]));
        Assert.True(File.Exists(snapPaths[4]));

        // Restore VERSION_3 (snapPaths[2])
        var (ok, err) = monitor.RestoreSnapshot(doc.Id, snapPaths[2], mainDocPath);
        Assert.True(ok, err);
        Assert.Equal("VERSION_3", File.ReadAllText(mainDocPath));

        // Verify a pre_restore safety backup was created
        Assert.Contains(Directory.GetFiles(docSnapDir, "*_pre_restore_*.docx"), f => File.ReadAllText(f) == "CURRENT_VERSION");
    }
}
