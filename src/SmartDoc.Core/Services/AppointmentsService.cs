using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Net.Sockets;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Google;
using Google.Apis.Auth.OAuth2;
using Google.Apis.Drive.v3;
using Google.Apis.Services;
using Google.Apis.Sheets.v4;
using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Utilities;

namespace SmartDoc.Core.Services;

public enum AppointmentMatchStatus
{
    NewPatient,
    ExistingExact,
    UncertainPhoneMatch
}

public sealed class AppointmentItem
{
    public DateOnly Date { get; set; }
    public TimeOnly Time { get; set; }
    public string FirstName { get; set; } = string.Empty;
    public string LastName { get; set; } = string.Empty;
    public string IdNumber { get; set; } = string.Empty;
    public string Phone { get; set; } = string.Empty;
    public string NormalizedPhone { get; set; } = string.Empty;
    public string VisitType { get; set; } = string.Empty;
    public string Notes { get; set; } = string.Empty;

    public AppointmentMatchStatus MatchStatus { get; set; }
    public long? MatchedPatientId { get; set; }
    public string? MatchedPatientName { get; set; }

    public string FullName => $"{FirstName} {LastName}".Trim();
    public string DateHeading => $"{Date:dd/MM/yyyy} ({GetHebrewDayName(Date.DayOfWeek)})";
    public string TimeDisplay => Time.ToString("HH:mm");
    public string StatusDisplay => MatchStatus switch
    {
        AppointmentMatchStatus.ExistingExact => "✓ קיים במערכת",
        AppointmentMatchStatus.UncertainPhoneMatch => $"⚠ טלפון זהה ל-{MatchedPatientName}",
        _ => "מטופל חדש"
    };

    private static string GetHebrewDayName(DayOfWeek day) => day switch
    {
        DayOfWeek.Sunday => "יום ראשון",
        DayOfWeek.Monday => "יום שני",
        DayOfWeek.Tuesday => "יום שלישי",
        DayOfWeek.Wednesday => "יום רביעי",
        DayOfWeek.Thursday => "יום חמישי",
        DayOfWeek.Friday => "יום שישי",
        DayOfWeek.Saturday => "שבת",
        _ => string.Empty
    };
}

public sealed class AppointmentsCache
{
    public DateTime LoadedAtUtc { get; set; }
    public string SourceLabel { get; set; } = string.Empty;
    public List<AppointmentItem> Items { get; set; } = [];
}

public sealed class DriveImportedFileState
{
    public string FileId { get; set; } = string.Empty;
    public string FileName { get; set; } = string.Empty;
    public DateTime? ModifiedTimeUtc { get; set; }
    public string? Md5Checksum { get; set; }
    public DateTime ImportedAtUtc { get; set; }
    public List<AppointmentItem> Items { get; set; } = [];
}

public sealed class DriveImportState
{
    public Dictionary<string, DriveImportedFileState> Files { get; set; } = new(StringComparer.Ordinal);
}

public sealed class AppointmentsService
{
    private const string GoogleSheetMimeType = "application/vnd.google-apps.spreadsheet";
    private const string ExcelMimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    private static readonly string[] RequiredColumns =
    [
        "תאריך",
        "שעה",
        "שם פרטי",
        "שם משפחה",
        "ת.ז.",
        "מספר טלפון ראשי"
    ];

    private static readonly string[] DateFormats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd"];
    private static readonly string[] TimeFormats = ["HH:mm", "H:mm", "HH:mm:ss"];

    private readonly SmartDocDatabase _db;
    private readonly string _cachePath;
    private readonly string _driveStatePath;

    public AppointmentsService(SmartDocDatabase db, string cachePath)
    {
        _db = db;
        _cachePath = Path.GetFullPath(cachePath);
        _driveStatePath = Path.Combine(Path.GetDirectoryName(_cachePath)!, "drive_import_state.json");
    }

    public static bool ValidateServiceAccountKey(string serviceAccountJsonPath, out string? errorMessage)
    {
        errorMessage = null;
        if (string.IsNullOrWhiteSpace(serviceAccountJsonPath) || !File.Exists(serviceAccountJsonPath))
        {
            errorMessage = $"קובץ מפתח Service Account לא נמצא:\n{serviceAccountJsonPath}";
            return false;
        }

        try
        {
            using var stream = File.OpenRead(serviceAccountJsonPath);
            using var doc = JsonDocument.Parse(stream);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
            {
                errorMessage = "קובץ המפתח (JSON) אינו תקין.";
                return false;
            }

            string? type = root.TryGetProperty("type", out var t) ? t.GetString() : null;
            string? clientEmail = root.TryGetProperty("client_email", out var ce) ? ce.GetString() : null;
            string? privateKey = root.TryGetProperty("private_key", out var pk) ? pk.GetString() : null;

            if (!string.Equals(type, "service_account", StringComparison.Ordinal) ||
                string.IsNullOrWhiteSpace(clientEmail) ||
                string.IsNullOrWhiteSpace(privateKey))
            {
                errorMessage = "קובץ המפתח (JSON) אינו קובץ Service Account תקני של Google.";
                return false;
            }

            return true;
        }
        catch (JsonException)
        {
            errorMessage = "קובץ המפתח (JSON) אינו תקין או פגום.";
            return false;
        }
        catch (Exception ex)
        {
            errorMessage = $"שגיאה בקריאת קובץ המפתח:\n{ex.Message}";
            return false;
        }
    }

    public async Task<(bool Success, AppointmentsCache? Data, string? ErrorMessage, List<AppointmentItem> NewlyImportedItems)> LoadFromGoogleDriveFolderAsync(
        string serviceAccountJsonPath,
        string folderId)
    {
        if (string.IsNullOrWhiteSpace(folderId))
            return (false, null, "מזהה תיקיית Google Drive אינו מוגדר בהגדרות.", []);

        if (!ValidateServiceAccountKey(serviceAccountJsonPath, out string? keyError))
            return (false, null, keyError, []);

        string trimmedFolderId = ExtractGoogleDriveId(folderId);

        try
        {
            GoogleCredential credential;
            await using (var stream = new FileStream(serviceAccountJsonPath, FileMode.Open, FileAccess.Read))
            {
                credential = GoogleCredential.FromStream(stream)
                    .CreateScoped(DriveService.Scope.DriveReadonly, SheetsService.Scope.SpreadsheetsReadonly);
            }

            var initializer = new BaseClientService.Initializer
            {
                HttpClientInitializer = credential,
                ApplicationName = "SmartDoc"
            };

            using var driveService = new DriveService(initializer);
            using var sheetsService = new SheetsService(initializer);

            // Verify folder or spreadsheet/Excel file exists and is shared with the service account
            var folderReq = driveService.Files.Get(trimmedFolderId);
            folderReq.Fields = "id, name, mimeType, modifiedTime, md5Checksum";
            folderReq.SupportsAllDrives = true;
            var folderMeta = await folderReq.ExecuteAsync();

            var driveFiles = new List<Google.Apis.Drive.v3.Data.File>();
            bool isFolder = string.Equals(folderMeta.MimeType, "application/vnd.google-apps.folder", StringComparison.Ordinal);
            bool isSingleSupportedFile = string.Equals(folderMeta.MimeType, GoogleSheetMimeType, StringComparison.Ordinal)
                || string.Equals(folderMeta.MimeType, ExcelMimeType, StringComparison.Ordinal);

            if (!isFolder && !isSingleSupportedFile)
            {
                return (false, null, "המזהה שהוזן אינו תיקייה או גיליון נתמך ב-Google Drive.", []);
            }

            if (isSingleSupportedFile)
            {
                driveFiles.Add(folderMeta);
            }
            else
            {
                // List all Google Sheets and .xlsx files in the folder (read-only)
                string? pageToken = null;
                do
                {
                    var listReq = driveService.Files.List();
                    listReq.Q = $"'{trimmedFolderId.Replace("'", "\\'")}' in parents and trashed = false and (mimeType = '{GoogleSheetMimeType}' or mimeType = '{ExcelMimeType}')";
                    listReq.Fields = "nextPageToken, files(id, name, mimeType, modifiedTime, md5Checksum)";
                    listReq.PageSize = 100;
                    listReq.PageToken = pageToken;
                    listReq.IncludeItemsFromAllDrives = true;
                    listReq.SupportsAllDrives = true;

                    var listResp = await listReq.ExecuteAsync();
                    if (listResp.Files is not null)
                    {
                        driveFiles.AddRange(listResp.Files);
                    }
                    pageToken = listResp.NextPageToken;
                } while (!string.IsNullOrEmpty(pageToken));
            }

            var state = LoadDriveState();
            var newlyImportedItems = new List<AppointmentItem>();
            var allItems = new List<AppointmentItem>();

            foreach (var file in driveFiles)
            {
                DateTime? modifiedUtc = file.ModifiedTimeDateTimeOffset?.UtcDateTime;
                bool alreadyImported = state.Files.TryGetValue(file.Id, out var existing)
                    && existing.ModifiedTimeUtc == modifiedUtc
                    && string.Equals(existing.Md5Checksum, file.Md5Checksum, StringComparison.Ordinal);

                if (alreadyImported && existing is not null)
                {
                    allItems.AddRange(existing.Items);
                    continue;
                }

                List<List<string>> rows;
                if (string.Equals(file.MimeType, GoogleSheetMimeType, StringComparison.Ordinal))
                {
                    var metaReq = sheetsService.Spreadsheets.Get(file.Id);
                    metaReq.Fields = "sheets.properties.title";
                    var sheetMeta = await metaReq.ExecuteAsync();
                    string? firstTab = sheetMeta.Sheets?.FirstOrDefault()?.Properties?.Title;
                    if (string.IsNullOrWhiteSpace(firstTab))
                    {
                        return (false, null, $"הגיליון \"{file.Name}\" ריק או ללא לשוניות.", []);
                    }

                    string range = $"'{firstTab.Replace("'", "''")}'!A:Z";
                    var valResp = await sheetsService.Spreadsheets.Values.Get(file.Id, range).ExecuteAsync();
                    rows = valResp.Values?
                        .Select(r => r.Select(c => c?.ToString() ?? string.Empty).ToList())
                        .ToList() ?? [];
                }
                else
                {
                    await using var ms = new MemoryStream();
                    var getReq = driveService.Files.Get(file.Id);
                    await getReq.DownloadAsync(ms);
                    ms.Position = 0;
                    rows = ReadExcelRows(ms);
                }

                var parsed = ParseRows(rows, out string? parseError);
                if (parseError is not null)
                {
                    return (false, null, $"בקובץ \"{file.Name}\":\n{parseError}", []);
                }

                state.Files[file.Id] = new DriveImportedFileState
                {
                    FileId = file.Id,
                    FileName = file.Name,
                    ModifiedTimeUtc = modifiedUtc,
                    Md5Checksum = file.Md5Checksum,
                    ImportedAtUtc = DateTime.UtcNow,
                    Items = parsed
                };

                newlyImportedItems.AddRange(parsed);
                allItems.AddRange(parsed);
            }

            // Deduplicate combined appointments
            var deduped = allItems
                .GroupBy(a => (a.Date, a.Time, Id: a.IdNumber.Trim(), First: a.FirstName.Trim(), Last: a.LastName.Trim()))
                .Select(g => g.First())
                .OrderBy(a => a.Date)
                .ThenBy(a => a.Time)
                .ToList();

            MatchWithDatabase(deduped);
            MatchWithDatabase(newlyImportedItems);

            SaveDriveState(state);

            var cache = new AppointmentsCache
            {
                LoadedAtUtc = DateTime.UtcNow,
                SourceLabel = $"Google Drive ({driveFiles.Count} קבצים)",
                Items = deduped
            };
            SaveCache(cache);
            return (true, cache, null, newlyImportedItems);
        }
        catch (GoogleApiException gex)
        {
            string msg = gex.HttpStatusCode switch
            {
                System.Net.HttpStatusCode.NotFound => "תיקיית ה-Google Drive לא נמצאה, או שלא שותפה עם כתובת ה-Service Account.",
                System.Net.HttpStatusCode.Forbidden => "אין הרשאת גישה לתיקיית ה-Google Drive. יש לוודא שהתיקייה שותפה עם כתובת ה-Service Account (בהרשאת צופה / Viewer).",
                System.Net.HttpStatusCode.Unauthorized => "קובץ המפתח (JSON) נדחה על ידי Google. יש לבדוק שהמפתח תקף וש-Drive API ו-Sheets API מופעלים.",
                _ => $"שגיאת Google Drive / Sheets ({(int)gex.HttpStatusCode}):\n{gex.Error?.Message ?? gex.Message}"
            };
            return (false, null, msg, []);
        }
        catch (Exception ex) when (ex is HttpRequestException or SocketException or TaskCanceledException)
        {
            return (false, null, "אין חיבור לאינטרנט או שלא ניתן להתחבר לשרתי Google.", []);
        }
        catch (Exception ex) when (ex is JsonException or FormatException or InvalidOperationException)
        {
            return (false, null, "קובץ המפתח (JSON) אינו תקין או פגום.", []);
        }
        catch (Exception ex)
        {
            return (false, null, $"טעינת התורים מ-Google Drive נכשלה:\n{ex.Message}", []);
        }
    }

    public (bool Success, AppointmentsCache? Data, string? ErrorMessage) LoadFromExcel(string xlsxPath)
    {
        try
        {
            if (!File.Exists(xlsxPath))
                return (false, null, $"קובץ Excel לא נמצא:\n{xlsxPath}");

            var rows = ReadExcelRows(xlsxPath);
            var items = ParseRows(rows, out string? parseError);
            if (parseError is not null)
                return (false, null, parseError);

            MatchWithDatabase(items);
            var cache = new AppointmentsCache
            {
                LoadedAtUtc = DateTime.UtcNow,
                SourceLabel = Path.GetFileName(xlsxPath),
                Items = items
            };
            SaveCache(cache);
            return (true, cache, null);
        }
        catch (Exception ex)
        {
            return (false, null, $"קריאת קובץ התורים נכשלה:\n{ex.Message}");
        }
    }

    public (bool Success, AppointmentsCache? Data, string? ErrorMessage) LoadNewestExcelFromFolder(string folderPath)
    {
        if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
            return (false, null, $"תיקיית קבצי ה-Excel אינה נגישה:\n{folderPath}");

        var newest = new DirectoryInfo(folderPath)
            .EnumerateFiles("*.xlsx", SearchOption.TopDirectoryOnly)
            .Where(f => !f.Name.StartsWith("~$", StringComparison.Ordinal))
            .OrderByDescending(f => f.LastWriteTimeUtc)
            .FirstOrDefault();

        if (newest is null)
            return (false, null, $"לא נמצאו קבצי .xlsx בתיקייה:\n{folderPath}");

        return LoadFromExcel(newest.FullName);
    }

    public AppointmentsCache? LoadCached()
    {
        if (!File.Exists(_cachePath)) return null;
        try
        {
            string json = File.ReadAllText(_cachePath);
            var cache = JsonSerializer.Deserialize<AppointmentsCache>(json);
            if (cache is not null)
            {
                MatchWithDatabase(cache.Items);
            }
            return cache;
        }
        catch
        {
            return null;
        }
    }

    public void MatchWithDatabase(List<AppointmentItem> items)
    {
        var allPatients = _db.SearchPatients();

        foreach (var item in items)
        {
            item.NormalizedPhone = PhoneNormalizer.Normalize(item.Phone);

            // 1. Match by ID number if available (exact or ignoring leading zeros)
            Patient? idMatch = null;
            if (!string.IsNullOrWhiteSpace(item.IdNumber))
            {
                string trimmedId = item.IdNumber.Trim();
                idMatch = allPatients.FirstOrDefault(p => string.Equals(p.IdNumber.Trim(), trimmedId, StringComparison.OrdinalIgnoreCase));
                if (idMatch is null)
                {
                    string normalizedItemId = NormalizeIdNumber(trimmedId);
                    if (!string.IsNullOrEmpty(normalizedItemId))
                    {
                        idMatch = allPatients.FirstOrDefault(p =>
                            string.Equals(NormalizeIdNumber(p.IdNumber), normalizedItemId, StringComparison.OrdinalIgnoreCase));
                    }
                }
            }

            if (idMatch is not null)
            {
                item.MatchStatus = AppointmentMatchStatus.ExistingExact;
                item.MatchedPatientId = idMatch.Id;
                item.MatchedPatientName = idMatch.FullName;
                continue;
            }

            // 2. Match by normalized phone
            if (!string.IsNullOrEmpty(item.NormalizedPhone))
            {
                var phoneMatches = allPatients
                    .Where(p => string.Equals(p.NormalizedPhone, item.NormalizedPhone, StringComparison.Ordinal))
                    .ToList();

                var exactNamePhone = phoneMatches.FirstOrDefault(p =>
                    string.Equals(p.FirstName.Trim(), item.FirstName.Trim(), StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(p.LastName.Trim(), item.LastName.Trim(), StringComparison.OrdinalIgnoreCase));

                if (exactNamePhone is not null)
                {
                    item.MatchStatus = AppointmentMatchStatus.ExistingExact;
                    item.MatchedPatientId = exactNamePhone.Id;
                    item.MatchedPatientName = exactNamePhone.FullName;
                    continue;
                }

                if (phoneMatches.Count > 0)
                {
                    item.MatchStatus = AppointmentMatchStatus.UncertainPhoneMatch;
                    item.MatchedPatientId = phoneMatches[0].Id;
                    item.MatchedPatientName = phoneMatches[0].FullName;
                    continue;
                }
            }

            item.MatchStatus = AppointmentMatchStatus.NewPatient;
            item.MatchedPatientId = null;
            item.MatchedPatientName = null;
        }
    }

    public static List<AppointmentItem> ParseRows(List<List<string>> rows, out string? errorMessage)
    {
        errorMessage = null;
        if (rows.Count == 0)
        {
            errorMessage = "הגיליון ריק.";
            return [];
        }

        // Find header row in first 10 rows
        int headerIndex = -1;
        Dictionary<string, int>? colMap = null;

        for (int i = 0; i < Math.Min(10, rows.Count); i++)
        {
            var candidate = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < rows[i].Count; c++)
            {
                string header = rows[i][c].Trim();
                if (!string.IsNullOrEmpty(header) && !candidate.ContainsKey(header))
                {
                    candidate[header] = c;
                }
            }

            if (candidate.ContainsKey("תאריך") && candidate.ContainsKey("שם פרטי"))
            {
                headerIndex = i;
                colMap = candidate;
                break;
            }
        }

        if (headerIndex < 0 || colMap is null)
        {
            errorMessage = "שורת הכותרות לא נמצאה בגיליון (חסרה עמודת 'תאריך' או 'שם פרטי').";
            return [];
        }

        var missing = RequiredColumns.Where(req => !colMap.ContainsKey(req)).ToList();
        if (missing.Count > 0)
        {
            errorMessage = $"מבנה הגיליון השתנה — חסרות העמודות הבאות:\n{string.Join(", ", missing)}";
            return [];
        }

        var result = new List<AppointmentItem>();
        for (int r = headerIndex + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            string Get(string col) => colMap.TryGetValue(col, out int idx) && idx < row.Count ? row[idx].Trim() : string.Empty;

            // Skip cancelled appointments
            string status = Get("סטטוס");
            if (!string.IsNullOrWhiteSpace(Get("תאריך ביטול")) ||
                string.Equals(status, "בוטל", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(status, "מבוטל", StringComparison.OrdinalIgnoreCase))
                continue;

            string rawDate = Get("תאריך");
            string first = Get("שם פרטי");
            string last = Get("שם משפחה");
            if (string.IsNullOrWhiteSpace(rawDate) || (string.IsNullOrWhiteSpace(first) && string.IsNullOrWhiteSpace(last)))
                continue;

            if (!TryParseDate(rawDate, out var date))
                continue;

            TryParseTime(Get("שעה"), out var time);

            result.Add(new AppointmentItem
            {
                Date = date,
                Time = time,
                FirstName = first,
                LastName = last,
                IdNumber = Get("ת.ז."),
                Phone = PhoneNormalizer.Normalize(Get("מספר טלפון ראשי")),
                NormalizedPhone = PhoneNormalizer.Normalize(Get("מספר טלפון ראשי")),
                VisitType = Get("סוג ביקור"),
                Notes = Get("הערה על התור")
            });
        }

        return result
            .OrderBy(a => a.Date)
            .ThenBy(a => a.Time)
            .ToList();
    }

    private void SaveCache(AppointmentsCache cache)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(_cachePath)!);
        File.WriteAllText(_cachePath, JsonSerializer.Serialize(cache));
    }

    public DriveImportState LoadDriveState()
    {
        if (!File.Exists(_driveStatePath)) return new DriveImportState();
        try
        {
            string json = File.ReadAllText(_driveStatePath);
            return JsonSerializer.Deserialize<DriveImportState>(json) ?? new DriveImportState();
        }
        catch
        {
            return new DriveImportState();
        }
    }

    public void SaveDriveState(DriveImportState state)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(_driveStatePath)!);
        File.WriteAllText(_driveStatePath, JsonSerializer.Serialize(state));
    }

    private static List<List<string>> ReadExcelRows(string xlsxPath)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ReadExcelRows(stream);
    }

    public static List<List<string>> ReadExcelRows(Stream xlsxStream)
    {
        using var doc = SpreadsheetDocument.Open(xlsxStream, false);
        var wbPart = doc.WorkbookPart!;
        var sheet = wbPart.Workbook.Descendants<Sheet>().First();
        var wsPart = (WorksheetPart)wbPart.GetPartById(sheet.Id!);
        var sharedStrings = wbPart.SharedStringTablePart?.SharedStringTable
            .Elements<SharedStringItem>()
            .Select(s => s.InnerText)
            .ToList() ?? [];

        var rows = new List<List<string>>();
        foreach (var row in wsPart.Worksheet.Descendants<Row>())
        {
            var rowValues = new List<string>();
            foreach (var cell in row.Elements<Cell>())
            {
                int colIdx = GetColumnIndex(cell.CellReference?.Value);
                while (rowValues.Count <= colIdx) rowValues.Add(string.Empty);

                string val = cell.CellValue?.InnerText ?? cell.InnerText;
                if (cell.DataType?.Value == CellValues.SharedString && int.TryParse(val, out int ssIdx) && ssIdx < sharedStrings.Count)
                {
                    val = sharedStrings[ssIdx];
                }
                rowValues[colIdx] = val;
            }
            rows.Add(rowValues);
        }
        return rows;
    }

    public static string ExtractGoogleDriveId(string input)
    {
        string trimmed = input.Trim();
        if (string.IsNullOrEmpty(trimmed)) return string.Empty;

        if (!Uri.TryCreate(trimmed, UriKind.Absolute, out var uri) ||
            !uri.Host.EndsWith("google.com", StringComparison.OrdinalIgnoreCase))
        {
            return trimmed;
        }

        // Check query parameter ?id=... (e.g. https://drive.google.com/open?id=...)
        if (!string.IsNullOrEmpty(uri.Query))
        {
            foreach (string part in uri.Query.TrimStart('?').Split('&', StringSplitOptions.RemoveEmptyEntries))
            {
                int eq = part.IndexOf('=');
                if (eq > 0 && string.Equals(part[..eq], "id", StringComparison.OrdinalIgnoreCase))
                {
                    string val = Uri.UnescapeDataString(part[(eq + 1)..]).Trim();
                    if (!string.IsNullOrEmpty(val)) return val;
                }
            }
        }

        // Check /d/<id> or /folders/<id>
        string[] segments = uri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < segments.Length - 1; i++)
        {
            if (string.Equals(segments[i], "d", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(segments[i], "folders", StringComparison.OrdinalIgnoreCase))
            {
                string candidate = segments[i + 1].Trim();
                if (!string.IsNullOrEmpty(candidate) && !string.Equals(candidate, "u", StringComparison.OrdinalIgnoreCase))
                {
                    return candidate;
                }
            }
        }

        return trimmed;
    }

    private static string NormalizeIdNumber(string id)
    {
        string trimmed = id.Trim();
        if (trimmed.Length > 0 && trimmed.All(char.IsDigit))
        {
            string stripped = trimmed.TrimStart('0');
            return stripped.Length > 0 ? stripped : "0";
        }
        return trimmed;
    }

    private static bool TryParseDate(string raw, out DateOnly date)
    {
        if (DateOnly.TryParseExact(raw.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
            return true;

        if (double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double oaDate) &&
            oaDate >= 1.0 && oaDate < 2958466.0)
        {
            date = DateOnly.FromDateTime(DateTime.FromOADate(oaDate));
            return true;
        }

        date = default;
        return false;
    }

    private static bool TryParseTime(string raw, out TimeOnly time)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            time = default;
            return false;
        }

        if (TimeOnly.TryParseExact(raw.Trim(), TimeFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out time))
            return true;

        if (double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double oaTime) &&
            oaTime >= 0.0)
        {
            double fraction = oaTime % 1.0;
            int totalMinutes = (int)Math.Round(fraction * 1440.0, MidpointRounding.AwayFromZero);
            if (totalMinutes >= 1440) totalMinutes = 0;
            time = new TimeOnly(totalMinutes / 60, totalMinutes % 60);
            return true;
        }

        time = default;
        return false;
    }

    private static int GetColumnIndex(string? cellRef)
    {
        if (string.IsNullOrEmpty(cellRef)) return 0;
        int col = 0;
        foreach (char c in cellRef)
        {
            if (char.IsLetter(c))
            {
                col = col * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
            }
            else break;
        }
        return Math.Max(0, col - 1);
    }
}
