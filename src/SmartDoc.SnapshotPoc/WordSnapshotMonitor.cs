using System.Collections.Concurrent;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml.Packaging;

namespace SmartDoc.SnapshotPoc;

/// <summary>
/// Monitors open Microsoft Word documents via COM (including documents opened directly from Windows)
/// and writes non-intrusive .docx snapshots from Word's live in-memory WordOpenXML without saving
/// over the original file, switching windows, or moving the cursor.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class WordSnapshotMonitor : IDisposable
{
    private const int RpcECallRejected = unchecked((int)0x80010001);
    private const int RpcEServerCallRetryLater = unchecked((int)0x8001010A);

    private readonly string _snapshotsRoot;
    private readonly string? _watchedFolder;
    private readonly TimeSpan _interval;
    private readonly TimeSpan _busyRetryDelay = TimeSpan.FromSeconds(3);

    private readonly ConcurrentDictionary<string, TrackedDocState> _tracked = new(StringComparer.OrdinalIgnoreCase);
    private readonly CancellationTokenSource _cts = new();
    private Thread? _staThread;
    private IConnectionPoint? _appEventsConnectionPoint;
    private int _appEventsCookie;
    private WordAppEventsSink? _appEventsSink;

    public event Action<string>? Log;

    public WordSnapshotMonitor(string snapshotsRoot, TimeSpan interval, string? watchedFolder = null)
    {
        _snapshotsRoot = Path.GetFullPath(snapshotsRoot);
        _interval = interval;
        _watchedFolder = string.IsNullOrWhiteSpace(watchedFolder) ? null : Path.GetFullPath(watchedFolder);
        Directory.CreateDirectory(_snapshotsRoot);
    }

    public void Start()
    {
        if (_staThread is not null) return;

        _staThread = new Thread(RunStaLoop)
        {
            IsBackground = true,
            Name = "WordComSnapshotMonitor"
        };
        _staThread.SetApartmentState(ApartmentState.STA);
        _staThread.Start();
    }

    public void Stop()
    {
        _cts.Cancel();
        _staThread?.Join(TimeSpan.FromSeconds(5));
        _staThread = null;
    }

    public void Dispose()
    {
        Stop();
        _cts.Dispose();
    }

    private void RunStaLoop()
    {
        WriteLog($"Monitor started. Interval: {_interval.TotalSeconds:0}s | Snapshots: {_snapshotsRoot}" +
                 (_watchedFolder is not null ? $" | Watching folder: {_watchedFolder}" : " | Watching all open .docx files"));

        var nextPollUtc = DateTime.UtcNow;

        while (!_cts.IsCancellationRequested)
        {
            try
            {
                if (DateTime.UtcNow >= nextPollUtc)
                {
                    var retrySoon = PollAndSnapshot();
                    nextPollUtc = DateTime.UtcNow + (retrySoon ? _busyRetryDelay : TimeSpan.FromSeconds(2));
                }

                PumpStaMessages();
                Thread.Sleep(100);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            catch (Exception ex)
            {
                WriteLog($"Unexpected monitor error: {ex.Message}");
                nextPollUtc = DateTime.UtcNow + TimeSpan.FromSeconds(5);
            }
        }

        DetachAppEvents();
        WriteLog("Monitor stopped.");
    }

    private bool PollAndSnapshot()
    {
        object? wordObj = ComActiveObjectHelper.TryGetActiveObject("Word.Application");
        if (wordObj is null)
        {
            DetachAppEvents();
            // Word is not running; clear active tracking if any
            if (!_tracked.IsEmpty)
            {
                _tracked.Clear();
                WriteLog("Word closed.");
            }
            return false;
        }

        EnsureAppEventsAttached(wordObj);

        dynamic wordApp = wordObj;
        bool needBusyRetry = false;
        var seenFullNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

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

                    seenFullNames.Add(fullName);

                    var state = _tracked.GetOrAdd(fullName, _ =>
                    {
                        WriteLog($"Detected open document: {fullName}");
                        return new TrackedDocState(fullName, name);
                    });

                    var now = DateTime.UtcNow;
                    if (state.LastCheckedUtc == DateTime.MinValue || (now - state.LastCheckedUtc) >= _interval)
                    {
                        if (!TrySnapshotDocument(doc, state, reason: "periodic"))
                        {
                            needBusyRetry = true;
                        }
                    }
                }
                catch (COMException ex) when (IsWordBusy(ex))
                {
                    WriteLog("Word is busy or showing a dialog; will retry shortly.");
                    needBusyRetry = true;
                }
                finally
                {
                    if (doc is not null) Marshal.ReleaseComObject(doc);
                }
            }

            // Detect documents that were closed since last poll
            foreach (var key in _tracked.Keys.ToArray())
            {
                if (!seenFullNames.Contains(key))
                {
                    _tracked.TryRemove(key, out _);
                    WriteLog($"Document closed: {key}");
                }
            }
        }
        catch (COMException ex) when (IsWordBusy(ex))
        {
            WriteLog("Word is busy or showing a dialog; will retry shortly.");
            needBusyRetry = true;
        }
        finally
        {
            Marshal.ReleaseComObject(wordObj);
        }

        return needBusyRetry;
    }

    private bool TrySnapshotDocument(dynamic doc, TrackedDocState state, string reason)
    {
        try
        {
            // WordOpenXML reads the complete in-memory document (unsaved text, headers, footers,
            // tables, images) without Save/SaveAs, without changing Selection, and without
            // marking the document clean or switching windows.
            string flatOpc = doc.WordOpenXML;
            state.LastCheckedUtc = DateTime.UtcNow;

            string hash = ComputeSha256(flatOpc);
            if (string.Equals(hash, state.LastContentHash, StringComparison.Ordinal))
            {
                WriteLog($"No changes in {state.Name} ({reason}); snapshot skipped.");
                return true;
            }

            string docFolderName = SanitizeFileName(Path.GetFileNameWithoutExtension(state.Name));
            string targetDir = Path.Combine(_snapshotsRoot, docFolderName);
            Directory.CreateDirectory(targetDir);

            string timestamp = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
            string snapshotPath = Path.Combine(targetDir, $"{docFolderName}_{timestamp}.docx");

            // Convert Flat OPC XML directly to a standard .docx file on disk
            using (var memDoc = WordprocessingDocument.FromFlatOpcString(flatOpc))
            {
                using var saved = memDoc.Clone(snapshotPath);
            }

            state.LastContentHash = hash;
            var fileInfo = new FileInfo(snapshotPath);
            WriteLog($"Snapshot saved ({reason}): {snapshotPath} ({fileInfo.Length:N0} bytes)");
            return true;
        }
        catch (COMException ex) when (IsWordBusy(ex))
        {
            WriteLog($"Word busy while snapshotting {state.Name}; retrying in {_busyRetryDelay.TotalSeconds:0}s.");
            return false;
        }
        catch (Exception ex)
        {
            WriteLog($"Failed to snapshot {state.Name}: {ex.Message}");
            return true;
        }
    }

    private bool ShouldMonitor(string fullName, string name)
    {
        if (string.IsNullOrWhiteSpace(fullName)) return false;
        if (name.StartsWith("~$", StringComparison.Ordinal)) return false;

        // Ignore snapshots we ourselves created if someone opens one to inspect it
        if (fullName.StartsWith(_snapshotsRoot, StringComparison.OrdinalIgnoreCase))
            return false;

        // Must be a .docx (or unsaved Document1 if no watched folder is set)
        bool isDocx = fullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase);
        if (_watchedFolder is not null)
        {
            return isDocx && fullName.StartsWith(_watchedFolder, StringComparison.OrdinalIgnoreCase);
        }

        return isDocx || !fullName.Contains(Path.DirectorySeparatorChar);
    }

    private static bool IsWordBusy(COMException ex) =>
        ex.HResult == RpcECallRejected || ex.HResult == RpcEServerCallRetryLater;

    private static string ComputeSha256(string text)
    {
        byte[] bytes = SHA256.HashData(Encoding.UTF8.GetBytes(text));
        return Convert.ToHexString(bytes);
    }

    private static string SanitizeFileName(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(c, '_');
        }
        return string.IsNullOrWhiteSpace(name) ? "Document" : name;
    }

    private void WriteLog(string message)
    {
        Log?.Invoke($"[{DateTime.Now:HH:mm:ss}] {message}");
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
                    WriteLog("Attached to Word DocumentBeforeClose events.");
                }
            }
        }
        catch (Exception ex)
        {
            WriteLog($"Could not attach Word close event (polling still active): {ex.Message}");
        }
    }

    private void DetachAppEvents()
    {
        if (_appEventsConnectionPoint is not null)
        {
            try
            {
                _appEventsConnectionPoint.Unadvise(_appEventsCookie);
                Marshal.ReleaseComObject(_appEventsConnectionPoint);
            }
            catch
            {
                // Ignore COM cleanup errors if Word already exited
            }
            finally
            {
                _appEventsConnectionPoint = null;
                _appEventsSink = null;
                _appEventsCookie = 0;
            }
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
            TrySnapshotDocument(doc, state, reason: "closing");
        }
        catch (Exception ex)
        {
            WriteLog($"Closing snapshot failed: {ex.Message}");
        }
    }

    private static void PumpStaMessages()
    {
        while (PeekMessage(out var msg, IntPtr.Zero, 0, 0, 1))
        {
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
    }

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
    public sealed class WordAppEventsSink(WordSnapshotMonitor owner) : IWordApplicationEvents4
    {
        public void DocumentBeforeClose(object Doc, ref bool Cancel)
        {
            owner.OnDocumentBeforeClose(Doc);
        }
    }

    private sealed class TrackedDocState(string fullName, string name)
    {
        public string FullName { get; } = fullName;
        public string Name { get; } = name;
        public DateTime LastCheckedUtc { get; set; } = DateTime.MinValue;
        public string? LastContentHash { get; set; }
    }
}
