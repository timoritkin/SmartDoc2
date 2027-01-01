using System.Collections.Concurrent;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using SmartDoc.Core.Data;

namespace SmartDoc.Core.Services;

[SupportedOSPlatform("windows")]
public sealed class SnapshotMonitorService : IDisposable
{
    private const int RpcECallRejected = unchecked((int)0x80010001);
    private const int RpcEServerCallRetryLater = unchecked((int)0x8001010A);

    private readonly SmartDocDatabase _db;
    private readonly ConcurrentDictionary<string, TrackedDocState> _tracked = new(StringComparer.OrdinalIgnoreCase);
    private readonly CancellationTokenSource _cts = new();

    private string _patientsRoot;
    private string _snapshotsRoot;
    private TimeSpan _interval;
    private int _retentionDays;
    private int _maxSnapshotsPerPatient;

    private Thread? _staThread;
    private IConnectionPoint? _appEventsConnectionPoint;
    private int _appEventsCookie;
    private WordAppEventsSink? _appEventsSink;

    public event Action<string>? StatusChanged;

    public SnapshotMonitorService(
        SmartDocDatabase db,
        string patientsRoot,
        string snapshotsRoot,
        TimeSpan interval,
        int retentionDays = 30,
        int maxSnapshotsPerPatient = 20)
    {
        _db = db;
        _patientsRoot = Path.GetFullPath(patientsRoot);
        _snapshotsRoot = Path.GetFullPath(snapshotsRoot);
        _interval = interval < TimeSpan.FromSeconds(10) ? TimeSpan.FromSeconds(10) : interval;
        _retentionDays = Math.Max(1, retentionDays);
        _maxSnapshotsPerPatient = Math.Max(1, maxSnapshotsPerPatient);
        Directory.CreateDirectory(_snapshotsRoot);
    }

    public void UpdateConfiguration(string patientsRoot, string snapshotsRoot, TimeSpan interval, int retentionDays, int maxSnapshotsPerPatient)
    {
        _patientsRoot = Path.GetFullPath(patientsRoot);
        _snapshotsRoot = Path.GetFullPath(snapshotsRoot);
        _interval = interval < TimeSpan.FromSeconds(10) ? TimeSpan.FromSeconds(10) : interval;
        _retentionDays = Math.Max(1, retentionDays);
        _maxSnapshotsPerPatient = Math.Max(1, maxSnapshotsPerPatient);
        Directory.CreateDirectory(_snapshotsRoot);
    }

    public void Start()
    {
        if (_staThread is not null) return;
        _staThread = new Thread(RunStaLoop)
        {
            IsBackground = true,
            Name = "SmartDocSnapshotMonitor"
        };
        _staThread.SetApartmentState(ApartmentState.STA);
        _staThread.Start();
    }

    public void Stop()
    {
        _cts.Cancel();
        _staThread?.Join(TimeSpan.FromSeconds(4));
        _staThread = null;
    }

    public void Dispose()
    {
        Stop();
        _cts.Dispose();
    }

    /// <summary>
    /// Enforces retention days and maximum snapshots per document/patient to keep disk usage bounded.
    /// </summary>
    public void PruneSnapshotsForDocument(long documentId)
    {
        var all = _db.GetSnapshotsForDocument(documentId);
        var cutoffUtc = DateTime.UtcNow.AddDays(-_retentionDays);

        for (int i = 0; i < all.Count; i++)
        {
            var snap = all[i];
            bool overCap = i >= _maxSnapshotsPerPatient;
            bool expired = snap.CreatedAt < cutoffUtc;

            if (overCap || expired || !File.Exists(snap.FilePath))
            {
                _db.DeleteSnapshotRecord(snap.Id);
                if (File.Exists(snap.FilePath))
                {
                    try { File.Delete(snap.FilePath); } catch { }
                }
            }
        }
    }

    /// <summary>
    /// Restores a snapshot over the patient's main document after saving a safety backup of the current file.
    /// </summary>
    public (bool Success, string? ErrorMessage) RestoreSnapshot(long documentId, string snapshotFilePath, string targetMainDocPath)
    {
        if (!File.Exists(snapshotFilePath))
        {
            return (false, "קובץ הגרסה שנבחר לא נמצא.");
        }

        if (File.Exists(targetMainDocPath) && WordDocumentService.IsFileOpenOrLocked(targetMainDocPath))
        {
            return (false, "מסמך ה-Word הראשי פתוח כרגע.\nנא לסגור אותו ב-Word לפני שחזור הגרסה.");
        }

        if (File.Exists(targetMainDocPath))
        {
            string safetyDir = Path.Combine(_snapshotsRoot, $"Doc_{documentId}");
            Directory.CreateDirectory(safetyDir);
            string baseName = Path.GetFileNameWithoutExtension(targetMainDocPath);
            string safetyPath = Path.Combine(safetyDir, $"{baseName}_pre_restore_{DateTime.Now:yyyy-MM-dd_HH-mm-ss}.docx");
            File.Copy(targetMainDocPath, safetyPath, overwrite: true);
            _db.AddSnapshot(documentId, safetyPath);
        }

        Directory.CreateDirectory(Path.GetDirectoryName(targetMainDocPath)!);
        File.Copy(snapshotFilePath, targetMainDocPath, overwrite: true);
        PruneSnapshotsForDocument(documentId);
        return (true, null);
    }

    private void RunStaLoop()
    {
        var nextPollUtc = DateTime.UtcNow;

        while (!_cts.IsCancellationRequested)
        {
            try
            {
                if (DateTime.UtcNow >= nextPollUtc)
                {
                    bool retrySoon = PollAndSnapshot();
                    nextPollUtc = DateTime.UtcNow + (retrySoon ? TimeSpan.FromSeconds(3) : TimeSpan.FromSeconds(2));
                }

                PumpStaMessages();
                Thread.Sleep(100);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            catch
            {
                nextPollUtc = DateTime.UtcNow + TimeSpan.FromSeconds(5);
            }
        }

        DetachAppEvents();
    }

    private bool PollAndSnapshot()
    {
        object? wordObj = TryGetActiveWord();
        if (wordObj is null)
        {
            DetachAppEvents();
            _tracked.Clear();
            return false;
        }

        EnsureAppEventsAttached(wordObj);

        dynamic wordApp = wordObj;
        bool needBusyRetry = false;
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        try
        {
            dynamic docs = wordApp.Documents;
            int count = docs.Count;

            for (int i = 1; i <= count; i++)
            {
                dynamic? doc = null;
                try
                {
                    doc = docs.Item(i);
                    string fullName = doc.FullName;
                    string name = doc.Name;

                    if (!ShouldMonitor(fullName, name))
                        continue;

                    seen.Add(fullName);
                    var state = _tracked.GetOrAdd(fullName, _ => new TrackedDocState(fullName, name));

                    var now = DateTime.UtcNow;
                    if (state.LastCheckedUtc == DateTime.MinValue || (now - state.LastCheckedUtc) >= _interval)
                    {
                        if (!TrySnapshotDocument(doc, state))
                        {
                            needBusyRetry = true;
                        }
                    }
                }
                catch (COMException ex) when (IsWordBusy(ex))
                {
                    needBusyRetry = true;
                }
                finally
                {
                    if (doc is not null) Marshal.ReleaseComObject(doc);
                }
            }

            foreach (var key in _tracked.Keys.ToArray())
            {
                if (!seen.Contains(key))
                {
                    _tracked.TryRemove(key, out _);
                }
            }
        }
        catch (COMException ex) when (IsWordBusy(ex))
        {
            needBusyRetry = true;
        }
        finally
        {
            Marshal.ReleaseComObject(wordObj);
        }

        return needBusyRetry;
    }

    private bool TrySnapshotDocument(dynamic doc, TrackedDocState state)
    {
        try
        {
            string flatOpc = doc.WordOpenXML;
            state.LastCheckedUtc = DateTime.UtcNow;

            string hash = ComputeSha256(flatOpc);
            if (string.Equals(hash, state.LastContentHash, StringComparison.Ordinal))
                return true;

            var docRecord = _db.GetDocumentByFilePath(state.FullName);
            string folderName = docRecord is not null ? $"Doc_{docRecord.Id}" : SanitizeFileName(Path.GetFileNameWithoutExtension(state.Name));
            string targetDir = Path.Combine(_snapshotsRoot, folderName);
            Directory.CreateDirectory(targetDir);

            string baseName = SanitizeFileName(Path.GetFileNameWithoutExtension(state.Name));
            string snapshotPath = Path.Combine(targetDir, $"{baseName}_{DateTime.Now:yyyy-MM-dd_HH-mm-ss}.docx");

            using (var memDoc = WordprocessingDocument.FromFlatOpcString(flatOpc))
            using (var saved = memDoc.Clone(snapshotPath))
            {
            }

            state.LastContentHash = hash;

            if (docRecord is not null)
            {
                _db.AddSnapshot(docRecord.Id, snapshotPath);
                PruneSnapshotsForDocument(docRecord.Id);
            }

            StatusChanged?.Invoke($"נשמרה גרסת גיבוי אוטומטית עבור {state.Name} ({DateTime.Now:HH:mm:ss})");
            return true;
        }
        catch (COMException ex) when (IsWordBusy(ex))
        {
            return false;
        }
        catch
        {
            return true;
        }
    }

    private bool ShouldMonitor(string fullName, string name)
    {
        if (string.IsNullOrWhiteSpace(fullName)) return false;
        if (name.StartsWith("~$", StringComparison.Ordinal)) return false;
        if (fullName.StartsWith(_snapshotsRoot, StringComparison.OrdinalIgnoreCase)) return false;

        return fullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) &&
               fullName.StartsWith(_patientsRoot, StringComparison.OrdinalIgnoreCase);
    }

    private void EnsureAppEventsAttached(object wordObj)
    {
        if (_appEventsConnectionPoint is not null) return;
        try
        {
            if (wordObj is IConnectionPointContainer cpc)
            {
                Guid iid = typeof(IWordApplicationEvents4).GUID;
                cpc.FindConnectionPoint(ref iid, out var cp);
                if (cp is not null)
                {
                    _appEventsSink = new WordAppEventsSink(this);
                    cp.Advise(_appEventsSink, out _appEventsCookie);
                    _appEventsConnectionPoint = cp;
                }
            }
        }
        catch { }
    }

    private void DetachAppEvents()
    {
        if (_appEventsConnectionPoint is null) return;
        try
        {
            _appEventsConnectionPoint.Unadvise(_appEventsCookie);
            Marshal.ReleaseComObject(_appEventsConnectionPoint);
        }
        catch { }
        finally
        {
            _appEventsConnectionPoint = null;
            _appEventsSink = null;
            _appEventsCookie = 0;
        }
    }

    internal void OnDocumentBeforeClose(object docObj)
    {
        try
        {
            dynamic doc = docObj;
            string fullName = doc.FullName;
            string name = doc.Name;
            if (!ShouldMonitor(fullName, name)) return;

            var state = _tracked.GetOrAdd(fullName, _ => new TrackedDocState(fullName, name));
            TrySnapshotDocument(doc, state);
        }
        catch { }
    }

    private static object? TryGetActiveWord()
    {
        try
        {
            CLSIDFromProgID("Word.Application", out var clsid);
            GetActiveObject(ref clsid, IntPtr.Zero, out var obj);
            return obj;
        }
        catch (COMException)
        {
            return null;
        }
    }

    private static bool IsWordBusy(COMException ex) =>
        ex.HResult == RpcECallRejected || ex.HResult == RpcEServerCallRetryLater;

    private static string ComputeSha256(string text) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));

    private static string SanitizeFileName(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return string.IsNullOrWhiteSpace(name) ? "Document" : name;
    }

    private static void PumpStaMessages()
    {
        while (PeekMessage(out var msg, IntPtr.Zero, 0, 0, 1))
        {
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
    }

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid rclsid, IntPtr pvReserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    [DllImport("ole32.dll", PreserveSig = false)]
    private static extern void CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    [DllImport("user32.dll")]
    private static extern bool PeekMessage(out NativeMessage lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

    [DllImport("user32.dll")]
    private static extern bool TranslateMessage(ref NativeMessage lpMsg);

    [DllImport("user32.dll")]
    private static extern IntPtr DispatchMessage(ref NativeMessage lpMsg);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMessage
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public int ptX;
        public int ptY;
    }

    [ComImport]
    [Guid("000209FE-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IWordApplicationEvents4
    {
        [DispId(6)]
        void DocumentBeforeClose([MarshalAs(UnmanagedType.IDispatch)] object Doc, [In, Out] ref bool Cancel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class WordAppEventsSink(SnapshotMonitorService owner) : IWordApplicationEvents4
    {
        public void DocumentBeforeClose(object Doc, ref bool Cancel) => owner.OnDocumentBeforeClose(Doc);
    }

    private sealed class TrackedDocState(string fullName, string name)
    {
        public string FullName { get; } = fullName;
        public string Name { get; } = name;
        public DateTime LastCheckedUtc { get; set; } = DateTime.MinValue;
        public string? LastContentHash { get; set; }
    }
}
