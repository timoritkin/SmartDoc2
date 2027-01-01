using System.IO;

namespace SmartDoc.Core.Utilities;

/// <summary>
/// Writes technical error logs without any patient names, IDs, or medical content.
/// </summary>
public static class ErrorLogger
{
    private static readonly object Sync = new();
    private static string _logsFolder = @"C:\SmartDocData\Logs";

    public static void Configure(string logsFolder)
    {
        _logsFolder = Path.GetFullPath(logsFolder);
        Directory.CreateDirectory(_logsFolder);
    }

    public static void LogError(string context, Exception ex)
    {
        try
        {
            Directory.CreateDirectory(_logsFolder);
            string logPath = Path.Combine(_logsFolder, $"smartdoc_{DateTime.Now:yyyy-MM-dd}.log");
            string entry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [{context}] {ex.GetType().Name}: {ex.Message}{Environment.NewLine}{ex.StackTrace}{Environment.NewLine}{new string('-', 60)}{Environment.NewLine}";

            lock (Sync)
            {
                File.AppendAllText(logPath, entry);
            }
        }
        catch
        {
            // Never throw from error logger
        }
    }
}
