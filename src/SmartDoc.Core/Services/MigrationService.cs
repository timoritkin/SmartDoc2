using System.Globalization;
using System.IO;
using Microsoft.Data.Sqlite;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Utilities;

namespace SmartDoc.Core.Services;

public sealed class MigrationPlan
{
    public string OldRootFolder { get; init; } = string.Empty;
    public string OldDbPath { get; init; } = string.Empty;
    public string OldPatientsFolder { get; init; } = string.Empty;
    public int TotalOldPatients { get; init; }
    public int TotalOldVisits { get; init; }
    public int TotalDiskDocxFiles { get; init; }
    public int NewPatientsToImport { get; init; }
    public int AlreadyImportedPatients { get; init; }
    public int FlaggedPatientsCount { get; init; }
    public List<MigrationPatientItem> Patients { get; } = [];
    public List<string> UnmatchedDiskFiles { get; } = [];
    public List<string> MultiFilePatients { get; } = [];
    public List<string> MissingFilesForVisits { get; } = [];
    public List<string> DataWarnings { get; } = [];
}

public sealed class MigrationPatientItem
{
    public Patient Patient { get; init; } = null!;
    public bool AlreadyExists { get; init; }
    public List<string> MatchedSourceFiles { get; } = [];
}

public sealed class MigrationResult
{
    public int ImportedPatients { get; init; }
    public int SkippedDuplicates { get; init; }
    public int CopiedDocuments { get; init; }
    public int FlaggedForReview { get; init; }
    public List<string> Notes { get; } = [];
}

public sealed class MigrationService
{
    private static readonly string[] OldBirthdateFormats =
        ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd"];

    private readonly SmartDocDatabase _targetDb;
    private readonly WordDocumentService _wordService;

    public MigrationService(SmartDocDatabase targetDb, WordDocumentService wordService)
    {
        _targetDb = targetDb;
        _wordService = wordService;
    }

    public MigrationPlan AnalyzeOldFolder(string oldRootFolder)
    {
        string root = Path.GetFullPath(oldRootFolder);
        string dbPath = Path.Combine(root, "Database", "patients.db");
        if (!File.Exists(dbPath))
        {
            throw new FileNotFoundException($"קובץ מסד הנתונים הישן לא נמצא:\n{dbPath}", dbPath);
        }

        string oldPatientsDir = Path.Combine(root, "My Patients");
        var diskDocxFiles = Directory.Exists(oldPatientsDir)
            ? Directory.GetFiles(oldPatientsDir, "*.docx", SearchOption.AllDirectories)
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                .ToList()
            : [];

        // Work on a temporary copy of the old SQLite DB so the original is never touched
        string tempDbCopy = Path.Combine(Path.GetTempPath(), $"smartdoc_old_copy_{Guid.NewGuid():N}.db");
        File.Copy(dbPath, tempDbCopy, overwrite: true);

        try
        {
            var connStr = new SqliteConnectionStringBuilder
            {
                DataSource = tempDbCopy,
                Mode = SqliteOpenMode.ReadOnly
            }.ToString();

            using var conn = new SqliteConnection(connStr);
            conn.Open();

            var oldPatients = ReadOldPatients(conn);
            var oldVisits = ReadOldVisits(conn);

            var plan = new MigrationPlan
            {
                OldRootFolder = root,
                OldDbPath = dbPath,
                OldPatientsFolder = oldPatientsDir,
                TotalOldPatients = oldPatients.Count,
                TotalOldVisits = oldVisits.Count,
                TotalDiskDocxFiles = diskDocxFiles.Count
            };

            var matchedDiskSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var existingPatients = _targetDb.SearchPatients();

            int newCount = 0;
            int alreadyCount = 0;
            int flaggedCount = 0;

            foreach (var old in oldPatients)
            {
                var reasons = new List<string>();

                if (!TryParseOldBirthdate(old.RawBirthdate, out var birthdate))
                {
                    reasons.Add($"תאריך לידה לא תקין ('{old.RawBirthdate}')");
                }

                if (string.IsNullOrWhiteSpace(old.RawId) || !old.RawId.All(char.IsDigit))
                {
                    reasons.Add($"ת.ז. לא תקינה ('{old.RawId}')");
                }

                var patient = new Patient
                {
                    IdNumber = old.RawId.Trim(),
                    FirstName = old.FirstName.Trim(),
                    LastName = old.LastName.Trim(),
                    Birthdate = birthdate,
                    Phone = old.Phone.Trim(),
                    NormalizedPhone = PhoneNormalizer.Normalize(old.Phone),
                    NeedsReview = reasons.Count > 0,
                    ReviewReason = reasons.Count > 0 ? string.Join("; ", reasons) : null
                };

                // Match visits -> disk files
                var visitsForPatient = oldVisits
                    .Where(v => string.Equals(v.PatientId, old.RawId, StringComparison.Ordinal))
                    .ToList();

                var matchedFiles = new List<string>();
                foreach (var v in visitsForPatient)
                {
                    string? resolved = ResolveOldDocxPath(v.DocxPath, oldPatientsDir, diskDocxFiles);
                    if (resolved is not null && File.Exists(resolved))
                    {
                        if (!matchedFiles.Contains(resolved, StringComparer.OrdinalIgnoreCase))
                        {
                            matchedFiles.Add(resolved);
                        }
                        matchedDiskSet.Add(resolved);
                    }
                    else
                    {
                        plan.MissingFilesForVisits.Add($"{patient.FullName} ({patient.IdNumber}): קובץ חסר ({Path.GetFileName(v.DocxPath)})");
                    }
                }

                // Fallback: match by <First>_<Last>_<Id>.docx on disk if no visit matched
                if (matchedFiles.Count == 0 && !string.IsNullOrWhiteSpace(patient.IdNumber))
                {
                    string expectedFileName = $"{patient.FirstName}_{patient.LastName}_{patient.IdNumber}.docx";
                    var byName = diskDocxFiles.FirstOrDefault(f =>
                        string.Equals(Path.GetFileName(f), expectedFileName, StringComparison.OrdinalIgnoreCase) &&
                        !matchedDiskSet.Contains(f));
                    if (byName is not null)
                    {
                        matchedFiles.Add(byName);
                        matchedDiskSet.Add(byName);
                    }
                }

                if (matchedFiles.Count > 1)
                {
                    patient.NeedsReview = true;
                    patient.ReviewReason = string.IsNullOrEmpty(patient.ReviewReason)
                        ? $"נמצאו {matchedFiles.Count} קבצי Word"
                        : $"{patient.ReviewReason}; נמצאו {matchedFiles.Count} קבצי Word";
                    plan.MultiFilePatients.Add($"{patient.FullName} ({patient.IdNumber}): {matchedFiles.Count} קבצים");
                }

                if (patient.NeedsReview)
                {
                    flaggedCount++;
                    plan.DataWarnings.Add($"{patient.FullName} ({patient.IdNumber}): {patient.ReviewReason}");
                }

                bool alreadyExists = IsDuplicatePatient(patient, existingPatients);
                if (alreadyExists) alreadyCount++;
                else newCount++;

                var item = new MigrationPatientItem
                {
                    Patient = patient,
                    AlreadyExists = alreadyExists
                };
                item.MatchedSourceFiles.AddRange(matchedFiles);
                plan.Patients.Add(item);
            }

            foreach (var f in diskDocxFiles)
            {
                if (!matchedDiskSet.Contains(f))
                {
                    plan.UnmatchedDiskFiles.Add(f);
                }
            }

            return new MigrationPlan
            {
                OldRootFolder = plan.OldRootFolder,
                OldDbPath = plan.OldDbPath,
                OldPatientsFolder = plan.OldPatientsFolder,
                TotalOldPatients = plan.TotalOldPatients,
                TotalOldVisits = plan.TotalOldVisits,
                TotalDiskDocxFiles = plan.TotalDiskDocxFiles,
                NewPatientsToImport = newCount,
                AlreadyImportedPatients = alreadyCount,
                FlaggedPatientsCount = flaggedCount
            }.CopyListsFrom(plan);
        }
        finally
        {
            if (File.Exists(tempDbCopy))
            {
                try { File.Delete(tempDbCopy); } catch { }
            }
        }
    }

    public MigrationResult ExecuteMigration(MigrationPlan plan)
    {
        int imported = 0;
        int skipped = 0;
        int copiedDocs = 0;
        int flagged = 0;
        var notes = new List<string>();

        foreach (var item in plan.Patients)
        {
            if (item.AlreadyExists)
            {
                skipped++;
                continue;
            }

            long newPatientId = _targetDb.AddPatient(item.Patient);
            item.Patient.Id = newPatientId;
            imported++;

            if (item.Patient.NeedsReview)
            {
                flagged++;
            }

            if (item.MatchedSourceFiles.Count == 1)
            {
                string srcDoc = item.MatchedSourceFiles[0];
                string destDoc = _wordService.BuildPatientDocumentPath(item.Patient);
                Directory.CreateDirectory(Path.GetDirectoryName(destDoc)!);

                if (!File.Exists(destDoc))
                {
                    File.Copy(srcDoc, destDoc, overwrite: false);
                }

                _targetDb.UpsertDocument(newPatientId, destDoc);
                copiedDocs++;
            }
            else if (item.MatchedSourceFiles.Count > 1)
            {
                notes.Add($"למטופל {item.Patient.FullName} ({item.Patient.IdNumber}) יש {item.MatchedSourceFiles.Count} קבצים — לא מועתק אוטומטית, יש לבחור ידנית.");
            }
        }

        return new MigrationResult
        {
            ImportedPatients = imported,
            SkippedDuplicates = skipped,
            CopiedDocuments = copiedDocs,
            FlaggedForReview = flagged
        }.WithNotes(notes);
    }

    private static bool IsDuplicatePatient(Patient candidate, List<Patient> existing)
    {
        if (!string.IsNullOrWhiteSpace(candidate.IdNumber))
        {
            if (existing.Any(e => string.Equals(e.IdNumber, candidate.IdNumber, StringComparison.OrdinalIgnoreCase)))
                return true;
        }

        return existing.Any(e =>
            string.Equals(e.FirstName, candidate.FirstName, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(e.LastName, candidate.LastName, StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrEmpty(candidate.NormalizedPhone) &&
            string.Equals(e.NormalizedPhone, candidate.NormalizedPhone, StringComparison.Ordinal));
    }

    private static string? ResolveOldDocxPath(string storedPath, string oldPatientsDir, List<string> diskDocxFiles)
    {
        if (string.IsNullOrWhiteSpace(storedPath)) return null;

        // Extract relative portion after "My Patients\" if present
        const string marker = "My Patients";
        int idx = storedPath.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (idx >= 0)
        {
            string rel = storedPath[(idx + marker.Length)..].TrimStart('\\', '/');
            string candidate = Path.Combine(oldPatientsDir, rel);
            if (File.Exists(candidate)) return candidate;
        }

        string fileName = Path.GetFileName(storedPath);
        return diskDocxFiles.FirstOrDefault(f =>
            string.Equals(Path.GetFileName(f), fileName, StringComparison.OrdinalIgnoreCase));
    }

    private static bool TryParseOldBirthdate(string raw, out DateOnly? date)
    {
        date = null;
        if (string.IsNullOrWhiteSpace(raw)) return false;
        if (!DateOnly.TryParseExact(raw.Trim(), OldBirthdateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
            return false;

        if (parsed > DateOnly.FromDateTime(DateTime.Today) || parsed.Year < 1900)
            return false;

        date = parsed;
        return true;
    }

    private static List<(string RawId, string FirstName, string LastName, string RawBirthdate, string Phone)> ReadOldPatients(SqliteConnection conn)
    {
        var list = new List<(string, string, string, string, string)>();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT CAST(patient_id AS TEXT), first_name, last_name, birthdate, phone_number FROM patients;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add((
                r.IsDBNull(0) ? "" : r.GetString(0),
                r.IsDBNull(1) ? "" : r.GetString(1),
                r.IsDBNull(2) ? "" : r.GetString(2),
                r.IsDBNull(3) ? "" : r.GetString(3),
                r.IsDBNull(4) ? "" : r.GetString(4)
            ));
        }
        return list;
    }

    private static List<(string PatientId, string VisitDate, string DocxPath)> ReadOldVisits(SqliteConnection conn)
    {
        var list = new List<(string, string, string)>();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT CAST(patient_id AS TEXT), visit_date, docx_path FROM visits;";
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add((
                r.IsDBNull(0) ? "" : r.GetString(0),
                r.IsDBNull(1) ? "" : r.GetString(1),
                r.IsDBNull(2) ? "" : r.GetString(2)
            ));
        }
        return list;
    }
}

internal static class MigrationExtensions
{
    public static MigrationPlan CopyListsFrom(this MigrationPlan target, MigrationPlan source)
    {
        target.Patients.AddRange(source.Patients);
        target.UnmatchedDiskFiles.AddRange(source.UnmatchedDiskFiles);
        target.MultiFilePatients.AddRange(source.MultiFilePatients);
        target.MissingFilesForVisits.AddRange(source.MissingFilesForVisits);
        target.DataWarnings.AddRange(source.DataWarnings);
        return target;
    }

    public static MigrationResult WithNotes(this MigrationResult result, List<string> notes)
    {
        result.Notes.AddRange(notes);
        return result;
    }
}
