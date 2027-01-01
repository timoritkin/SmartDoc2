using System.Globalization;
using System.IO;
using Microsoft.Data.Sqlite;
using SmartDoc.Core.Models;
using SmartDoc.Core.Utilities;

namespace SmartDoc.Core.Data;

public sealed class SmartDocDatabase
{
    private readonly string _connectionString;

    public string DatabasePath { get; }

    public SmartDocDatabase(string databasePath)
    {
        DatabasePath = Path.GetFullPath(databasePath);
        string? dir = Path.GetDirectoryName(DatabasePath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        _connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = DatabasePath,
            Mode = SqliteOpenMode.ReadWriteCreate,
            ForeignKeys = true
        }.ToString();
    }

    public void Initialize()
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            CREATE TABLE IF NOT EXISTS Patients (
                Id INTEGER PRIMARY KEY AUTOINCREMENT,
                IdNumber TEXT NOT NULL DEFAULT '',
                FirstName TEXT NOT NULL,
                LastName TEXT NOT NULL,
                Birthdate TEXT NULL,
                Phone TEXT NOT NULL DEFAULT '',
                NormalizedPhone TEXT NOT NULL DEFAULT '',
                NeedsReview INTEGER NOT NULL DEFAULT 0,
                ReviewReason TEXT NULL,
                CreatedAt TEXT NOT NULL,
                UpdatedAt TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS IX_Patients_IdNumber ON Patients(IdNumber);
            CREATE INDEX IF NOT EXISTS IX_Patients_NormalizedPhone ON Patients(NormalizedPhone);
            CREATE INDEX IF NOT EXISTS IX_Patients_Name ON Patients(FirstName, LastName);

            CREATE TABLE IF NOT EXISTS Documents (
                Id INTEGER PRIMARY KEY AUTOINCREMENT,
                PatientId INTEGER NOT NULL UNIQUE,
                FilePath TEXT NOT NULL,
                CreatedAt TEXT NOT NULL,
                UpdatedAt TEXT NOT NULL,
                FOREIGN KEY (PatientId) REFERENCES Patients(Id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS Snapshots (
                Id INTEGER PRIMARY KEY AUTOINCREMENT,
                DocumentId INTEGER NOT NULL,
                FilePath TEXT NOT NULL,
                CreatedAt TEXT NOT NULL,
                FOREIGN KEY (DocumentId) REFERENCES Documents(Id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS EmailLogs (
                Id INTEGER PRIMARY KEY AUTOINCREMENT,
                PatientId INTEGER NOT NULL,
                AttachedFileNames TEXT NOT NULL,
                Recipient TEXT NOT NULL,
                SentAt TEXT NOT NULL,
                Status TEXT NOT NULL,
                FOREIGN KEY (PatientId) REFERENCES Patients(Id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS Settings (
                Key TEXT PRIMARY KEY,
                Value TEXT NOT NULL
            );
            """;
        cmd.ExecuteNonQuery();
    }

    public List<Patient> SearchPatients(string? query = null, bool onlyNeedsReview = false)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();

        var conditions = new List<string>();
        if (onlyNeedsReview)
        {
            conditions.Add("(NeedsReview = 1 OR Birthdate IS NULL OR Birthdate = '')");
        }

        if (!string.IsNullOrWhiteSpace(query))
        {
            string trimmed = query.Trim();
            string normalizedDigits = PhoneNormalizer.NormalizeSearchQuery(trimmed);
            cmd.Parameters.AddWithValue("@q", $"%{trimmed}%");

            if (!string.IsNullOrEmpty(normalizedDigits))
            {
                cmd.Parameters.AddWithValue("@qDigits", $"%{normalizedDigits}%");
                conditions.Add(
                    "(FirstName LIKE @q OR LastName LIKE @q OR (FirstName || ' ' || LastName) LIKE @q " +
                    "OR IdNumber LIKE @q OR Phone LIKE @q OR NormalizedPhone LIKE @qDigits)");
            }
            else
            {
                conditions.Add(
                    "(FirstName LIKE @q OR LastName LIKE @q OR (FirstName || ' ' || LastName) LIKE @q OR IdNumber LIKE @q)");
            }
        }

        string where = conditions.Count > 0 ? "WHERE " + string.Join(" AND ", conditions) : string.Empty;
        cmd.CommandText = $"""
            SELECT Id, IdNumber, FirstName, LastName, Birthdate, Phone, NormalizedPhone,
                   NeedsReview, ReviewReason, CreatedAt, UpdatedAt
            FROM Patients
            {where}
            ORDER BY UpdatedAt DESC, Id DESC;
            """;

        var list = new List<Patient>();
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            list.Add(ReadPatient(reader));
        }
        return list;
    }

    public Patient? GetPatientById(long id)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, IdNumber, FirstName, LastName, Birthdate, Phone, NormalizedPhone,
                   NeedsReview, ReviewReason, CreatedAt, UpdatedAt
            FROM Patients
            WHERE Id = @id;
            """;
        cmd.Parameters.AddWithValue("@id", id);

        using var reader = cmd.ExecuteReader();
        return reader.Read() ? ReadPatient(reader) : null;
    }

    public Patient? FindByIdNumber(string idNumber)
    {
        if (string.IsNullOrWhiteSpace(idNumber)) return null;
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, IdNumber, FirstName, LastName, Birthdate, Phone, NormalizedPhone,
                   NeedsReview, ReviewReason, CreatedAt, UpdatedAt
            FROM Patients
            WHERE IdNumber = @idNumber
            LIMIT 1;
            """;
        cmd.Parameters.AddWithValue("@idNumber", idNumber.Trim());

        using var reader = cmd.ExecuteReader();
        return reader.Read() ? ReadPatient(reader) : null;
    }

    public long AddPatient(Patient patient)
    {
        var now = DateTime.UtcNow;
        patient.CreatedAt = now;
        patient.UpdatedAt = now;
        patient.NormalizedPhone = PhoneNormalizer.Normalize(patient.Phone);

        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO Patients (
                IdNumber, FirstName, LastName, Birthdate, Phone, NormalizedPhone,
                NeedsReview, ReviewReason, CreatedAt, UpdatedAt
            ) VALUES (
                @idNumber, @firstName, @lastName, @birthdate, @phone, @normalizedPhone,
                @needsReview, @reviewReason, @createdAt, @updatedAt
            );
            SELECT last_insert_rowid();
            """;
        BindPatientParams(cmd, patient);
        patient.Id = (long)(cmd.ExecuteScalar() ?? 0L);
        return patient.Id;
    }

    public void UpdatePatient(Patient patient)
    {
        patient.UpdatedAt = DateTime.UtcNow;
        patient.NormalizedPhone = PhoneNormalizer.Normalize(patient.Phone);

        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            UPDATE Patients
            SET IdNumber = @idNumber,
                FirstName = @firstName,
                LastName = @lastName,
                Birthdate = @birthdate,
                Phone = @phone,
                NormalizedPhone = @normalizedPhone,
                NeedsReview = @needsReview,
                ReviewReason = @reviewReason,
                UpdatedAt = @updatedAt
            WHERE Id = @id;
            """;
        cmd.Parameters.AddWithValue("@id", patient.Id);
        BindPatientParams(cmd, patient);
        cmd.ExecuteNonQuery();
    }

    public PatientDocument? GetDocumentForPatient(long patientId)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, PatientId, FilePath, CreatedAt, UpdatedAt
            FROM Documents
            WHERE PatientId = @patientId
            LIMIT 1;
            """;
        cmd.Parameters.AddWithValue("@patientId", patientId);

        using var reader = cmd.ExecuteReader();
        if (!reader.Read()) return null;

        return new PatientDocument
        {
            Id = reader.GetInt64(0),
            PatientId = reader.GetInt64(1),
            FilePath = reader.GetString(2),
            CreatedAt = ParseDateTime(reader.GetString(3)),
            UpdatedAt = ParseDateTime(reader.GetString(4))
        };
    }

    public PatientDocument UpsertDocument(long patientId, string filePath)
    {
        var now = DateTime.UtcNow;
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO Documents (PatientId, FilePath, CreatedAt, UpdatedAt)
            VALUES (@patientId, @filePath, @now, @now)
            ON CONFLICT(PatientId) DO UPDATE SET
                FilePath = excluded.FilePath,
                UpdatedAt = excluded.UpdatedAt;
            """;
        cmd.Parameters.AddWithValue("@patientId", patientId);
        cmd.Parameters.AddWithValue("@filePath", filePath);
        cmd.Parameters.AddWithValue("@now", now.ToString("O", CultureInfo.InvariantCulture));
        cmd.ExecuteNonQuery();

        return GetDocumentForPatient(patientId)!;
    }

    public PatientDocument? GetDocumentByFilePath(string filePath)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, PatientId, FilePath, CreatedAt, UpdatedAt
            FROM Documents
            WHERE LOWER(FilePath) = LOWER(@filePath)
            LIMIT 1;
            """;
        cmd.Parameters.AddWithValue("@filePath", Path.GetFullPath(filePath));

        using var reader = cmd.ExecuteReader();
        if (!reader.Read()) return null;

        return new PatientDocument
        {
            Id = reader.GetInt64(0),
            PatientId = reader.GetInt64(1),
            FilePath = reader.GetString(2),
            CreatedAt = ParseDateTime(reader.GetString(3)),
            UpdatedAt = ParseDateTime(reader.GetString(4))
        };
    }

    public long AddSnapshot(long documentId, string filePath)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO Snapshots (DocumentId, FilePath, CreatedAt)
            VALUES (@docId, @filePath, @createdAt);
            SELECT last_insert_rowid();
            """;
        cmd.Parameters.AddWithValue("@docId", documentId);
        cmd.Parameters.AddWithValue("@filePath", filePath);
        cmd.Parameters.AddWithValue("@createdAt", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture));
        return (long)(cmd.ExecuteScalar() ?? 0L);
    }

    public List<DocumentSnapshot> GetSnapshotsForDocument(long documentId)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, DocumentId, FilePath, CreatedAt
            FROM Snapshots
            WHERE DocumentId = @docId
            ORDER BY CreatedAt DESC, Id DESC;
            """;
        cmd.Parameters.AddWithValue("@docId", documentId);

        var list = new List<DocumentSnapshot>();
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add(new DocumentSnapshot
            {
                Id = r.GetInt64(0),
                DocumentId = r.GetInt64(1),
                FilePath = r.GetString(2),
                CreatedAt = ParseDateTime(r.GetString(3))
            });
        }
        return list;
    }

    public void DeleteSnapshotRecord(long snapshotId)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM Snapshots WHERE Id = @id;";
        cmd.Parameters.AddWithValue("@id", snapshotId);
        cmd.ExecuteNonQuery();
    }

    public void AddEmailLog(long patientId, string attachedFileNames, string recipient, string status)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO EmailLogs (PatientId, AttachedFileNames, Recipient, SentAt, Status)
            VALUES (@patientId, @files, @recipient, @sentAt, @status);
            """;
        cmd.Parameters.AddWithValue("@patientId", patientId);
        cmd.Parameters.AddWithValue("@files", attachedFileNames);
        cmd.Parameters.AddWithValue("@recipient", recipient);
        cmd.Parameters.AddWithValue("@sentAt", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture));
        cmd.Parameters.AddWithValue("@status", status);
        cmd.ExecuteNonQuery();
    }

    public List<EmailLog> GetEmailLogsForPatient(long patientId)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            SELECT Id, PatientId, AttachedFileNames, Recipient, SentAt, Status
            FROM EmailLogs
            WHERE PatientId = @patientId
            ORDER BY SentAt DESC, Id DESC;
            """;
        cmd.Parameters.AddWithValue("@patientId", patientId);

        var list = new List<EmailLog>();
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add(new EmailLog
            {
                Id = r.GetInt64(0),
                PatientId = r.GetInt64(1),
                AttachedFileNames = r.GetString(2),
                Recipient = r.GetString(3),
                SentAt = ParseDateTime(r.GetString(4)),
                Status = r.GetString(5)
            });
        }
        return list;
    }

    public string? GetSetting(string key)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT Value FROM Settings WHERE Key = @key;";
        cmd.Parameters.AddWithValue("@key", key);
        return cmd.ExecuteScalar() as string;
    }

    public void SetSetting(string key, string value)
    {
        using var conn = OpenConnection();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO Settings (Key, Value) VALUES (@key, @value)
            ON CONFLICT(Key) DO UPDATE SET Value = excluded.Value;
            """;
        cmd.Parameters.AddWithValue("@key", key);
        cmd.Parameters.AddWithValue("@value", value);
        cmd.ExecuteNonQuery();
    }

    private SqliteConnection OpenConnection()
    {
        var conn = new SqliteConnection(_connectionString);
        conn.Open();
        return conn;
    }

    private static void BindPatientParams(SqliteCommand cmd, Patient p)
    {
        cmd.Parameters.AddWithValue("@idNumber", p.IdNumber.Trim());
        cmd.Parameters.AddWithValue("@firstName", p.FirstName.Trim());
        cmd.Parameters.AddWithValue("@lastName", p.LastName.Trim());
        cmd.Parameters.AddWithValue("@birthdate", p.Birthdate is null ? DBNull.Value : p.Birthdate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        cmd.Parameters.AddWithValue("@phone", p.Phone.Trim());
        cmd.Parameters.AddWithValue("@normalizedPhone", p.NormalizedPhone);
        cmd.Parameters.AddWithValue("@needsReview", p.NeedsReview ? 1 : 0);
        cmd.Parameters.AddWithValue("@reviewReason", string.IsNullOrWhiteSpace(p.ReviewReason) ? DBNull.Value : p.ReviewReason);
        cmd.Parameters.AddWithValue("@createdAt", p.CreatedAt.ToString("O", CultureInfo.InvariantCulture));
        cmd.Parameters.AddWithValue("@updatedAt", p.UpdatedAt.ToString("O", CultureInfo.InvariantCulture));
    }

    private static Patient ReadPatient(SqliteDataReader r)
    {
        DateOnly? birthdate = null;
        if (!r.IsDBNull(4))
        {
            string rawDate = r.GetString(4);
            if (DateOnly.TryParseExact(rawDate, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
            {
                birthdate = parsed;
            }
        }

        return new Patient
        {
            Id = r.GetInt64(0),
            IdNumber = r.GetString(1),
            FirstName = r.GetString(2),
            LastName = r.GetString(3),
            Birthdate = birthdate,
            Phone = r.GetString(5),
            NormalizedPhone = r.GetString(6),
            NeedsReview = r.GetInt64(7) == 1,
            ReviewReason = r.IsDBNull(8) ? null : r.GetString(8),
            CreatedAt = ParseDateTime(r.GetString(9)),
            UpdatedAt = ParseDateTime(r.GetString(10))
        };
    }

    private static DateTime ParseDateTime(string iso) =>
        DateTime.TryParse(iso, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var dt)
            ? dt
            : DateTime.UtcNow;
}
