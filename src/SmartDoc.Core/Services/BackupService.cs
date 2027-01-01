using System.IO;
using Microsoft.Data.Sqlite;

namespace SmartDoc.Core.Services;

public sealed class BackupService
{
    public static (bool Success, string? BackupPath, string? ErrorMessage) CreateFullBackup(
        string dbPath,
        string patientsFolder,
        string templateFolder,
        string backupDestinationRoot)
    {
        if (string.IsNullOrWhiteSpace(backupDestinationRoot))
            return (false, null, "תיקיית היעד לגיבוי היומי אינה מוגדרת.");

        try
        {
            string stamp = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
            string targetDir = Path.Combine(Path.GetFullPath(backupDestinationRoot), $"SmartDocBackup_{stamp}");
            Directory.CreateDirectory(targetDir);

            // Safe hot backup of SQLite database
            if (File.Exists(dbPath))
            {
                string destDb = Path.Combine(targetDir, "smartdoc.db");
                using var source = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = dbPath, Mode = SqliteOpenMode.ReadOnly }.ToString());
                using var dest = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = destDb, Mode = SqliteOpenMode.ReadWriteCreate }.ToString());
                source.Open();
                dest.Open();
                source.BackupDatabase(dest);
            }

            if (Directory.Exists(patientsFolder))
            {
                CopyDirectory(patientsFolder, Path.Combine(targetDir, "Patients"));
            }

            if (Directory.Exists(templateFolder))
            {
                CopyDirectory(templateFolder, Path.Combine(targetDir, "Template"));
            }

            return (true, targetDir, null);
        }
        catch (Exception ex)
        {
            return (false, null, $"יצירת הגיבוי נכשלה:\n{ex.Message}");
        }
    }

    public static (bool Success, string? ErrorMessage) RestoreFullBackup(
        string backupFolder,
        string targetDbPath,
        string targetPatientsFolder,
        string targetTemplateFolder)
    {
        if (string.IsNullOrWhiteSpace(backupFolder) || !Directory.Exists(backupFolder))
            return (false, "תיקיית הגיבוי שנבחרה אינה קיימת.");

        string backupDb = Path.Combine(backupFolder, "smartdoc.db");
        if (!File.Exists(backupDb))
            return (false, "תיקיית הגיבוי אינה מכילה קובץ smartdoc.db תקין.");

        try
        {
            SqliteConnection.ClearAllPools();

            Directory.CreateDirectory(Path.GetDirectoryName(targetDbPath)!);
            File.Copy(backupDb, targetDbPath, overwrite: true);

            string backupPatients = Path.Combine(backupFolder, "Patients");
            if (Directory.Exists(backupPatients))
            {
                CopyDirectory(backupPatients, targetPatientsFolder);
            }

            string backupTemplate = Path.Combine(backupFolder, "Template");
            if (Directory.Exists(backupTemplate))
            {
                CopyDirectory(backupTemplate, targetTemplateFolder);
            }

            return (true, null);
        }
        catch (Exception ex)
        {
            return (false, $"שחזור הגיבוי נכשל:\n{ex.Message}");
        }
    }

    private static void CopyDirectory(string sourceDir, string destDir)
    {
        Directory.CreateDirectory(destDir);
        foreach (string file in Directory.GetFiles(sourceDir))
        {
            string name = Path.GetFileName(file);
            if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
            File.Copy(file, Path.Combine(destDir, name), overwrite: true);
        }

        foreach (string subDir in Directory.GetDirectories(sourceDir))
        {
            string name = Path.GetFileName(subDir);
            CopyDirectory(subDir, Path.Combine(destDir, name));
        }
    }
}
