using System.IO;
using SmartDoc.Core.Models;

namespace SmartDoc.Core.Services;

public sealed class PdfFileItem
{
    public string FullPath { get; init; } = string.Empty;
    public string FileName { get; init; } = string.Empty;
    public DateTime LastModified { get; init; }
    public long SizeBytes { get; init; }
    public bool IsPatientMatch { get; init; }
    public bool IsSelected { get; set; }

    public string ModifiedDisplay => LastModified.ToString("dd/MM/yyyy HH:mm");
    public string SizeDisplay => $"{Math.Max(1, SizeBytes / 1024)} KB";
    public string MatchBadge => IsPatientMatch ? "★ התאמה למטופל" : string.Empty;
}

public static class PdfFolderService
{
    public static (bool Accessible, List<PdfFileItem> Files, string? ErrorMessage) ListPdfs(
        string? folderPath,
        string? searchQuery = null,
        Patient? prioritizeForPatient = null)
    {
        if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
        {
            return (false, [], $"תיקיית ה-PDF אינה נגישה או לא קיימת:\n{folderPath}");
        }

        try
        {
            var files = new DirectoryInfo(folderPath)
                .EnumerateFiles("*.pdf", SearchOption.TopDirectoryOnly)
                .Select(fi =>
                {
                    bool isMatch = prioritizeForPatient is not null && IsMatchForPatient(fi.Name, prioritizeForPatient);
                    return new PdfFileItem
                    {
                        FullPath = fi.FullName,
                        FileName = fi.Name,
                        LastModified = fi.LastWriteTime,
                        SizeBytes = fi.Length,
                        IsPatientMatch = isMatch
                    };
                });

            if (!string.IsNullOrWhiteSpace(searchQuery))
            {
                string q = searchQuery.Trim();
                files = files.Where(f => f.FileName.Contains(q, StringComparison.OrdinalIgnoreCase));
            }

            var sorted = files
                .OrderByDescending(f => f.IsPatientMatch)
                .ThenByDescending(f => f.LastModified)
                .ToList();

            return (true, sorted, null);
        }
        catch (Exception ex)
        {
            return (false, [], $"שגיאה בקריאת תיקיית ה-PDF:\n{ex.Message}");
        }
    }

    private static bool IsMatchForPatient(string fileName, Patient patient)
    {
        string id = patient.IdNumber.Trim();
        if (!string.IsNullOrEmpty(id))
        {
            if (fileName.Contains(id, StringComparison.OrdinalIgnoreCase))
                return true;

            // Handle leading zero differences (e.g., 038614327 vs 38614327)
            string trimmedZero = id.TrimStart('0');
            if (trimmedZero.Length >= 5 && fileName.Contains(trimmedZero, StringComparison.OrdinalIgnoreCase))
                return true;
        }

        if (!string.IsNullOrWhiteSpace(patient.LastName) &&
            fileName.Contains(patient.LastName.Trim(), StringComparison.OrdinalIgnoreCase))
            return true;

        if (!string.IsNullOrWhiteSpace(patient.FirstName) &&
            fileName.Contains(patient.FirstName.Trim(), StringComparison.OrdinalIgnoreCase))
            return true;

        return false;
    }
}
