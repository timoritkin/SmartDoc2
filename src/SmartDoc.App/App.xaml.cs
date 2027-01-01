using System.Drawing;
using System.IO;
using System.Windows;
using System.Windows.Threading;
using SmartDoc.Core.Data;
using SmartDoc.Core.Services;
using SmartDoc.Core.Utilities;
using Application = System.Windows.Application;
using Forms = System.Windows.Forms;

namespace SmartDoc.App;

public partial class App : Application
{
    public static string DataRoot { get; } = @"C:\SmartDocData";
    public SmartDocDatabase Database { get; private set; } = null!;
    public WordDocumentService WordService { get; private set; } = null!;
    public SnapshotMonitorService SnapshotMonitor { get; private set; } = null!;

    private Forms.NotifyIcon? _trayIcon;
    private bool _isExiting;
    private Mutex? _singleInstanceMutex;
    private EventWaitHandle? _showWindowEvent;
    private ManualResetEventSlim? _stopListenerEvent;
    private DispatcherTimer? _dailyBackupTimer;

    private const string SingleInstanceMutexName = "SmartDoc_SingleInstance_Mutex";
    private const string SingleInstanceShowEventName = "SmartDoc_SingleInstance_ShowEvent";

    protected override void OnStartup(StartupEventArgs e)
    {
        ErrorLogger.Configure(Path.Combine(DataRoot, "Logs"));
        AppDomain.CurrentDomain.UnhandledException += (_, args) =>
        {
            if (args.ExceptionObject is Exception ex) ErrorLogger.LogError("UnhandledException", ex);
        };
        DispatcherUnhandledException += (_, args) =>
        {
            ErrorLogger.LogError("DispatcherUnhandledException", args.Exception);
            MessageBox.Show($"אירעה שגיאה לא צפויה:\n{args.Exception.Message}", "SmartDoc", MessageBoxButton.OK, MessageBoxImage.Error, MessageBoxResult.OK, MessageBoxOptions.RightAlign | MessageBoxOptions.RtlReading);
            args.Handled = true;
        };

        _singleInstanceMutex = new Mutex(true, SingleInstanceMutexName, out bool createdNew);
        if (!createdNew)
        {
            try
            {
                if (EventWaitHandle.TryOpenExisting(SingleInstanceShowEventName, out EventWaitHandle? existingEvent))
                {
                    using (existingEvent)
                    {
                        existingEvent.Set();
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.LogError("SingleInstanceSignal", ex);
            }

            _singleInstanceMutex.Dispose();
            _singleInstanceMutex = null;
            Shutdown();
            return;
        }

        _showWindowEvent = new EventWaitHandle(false, EventResetMode.AutoReset, SingleInstanceShowEventName);
        _stopListenerEvent = new ManualResetEventSlim(false);
        StartSingleInstanceListener();

        base.OnStartup(e);
        ShutdownMode = ShutdownMode.OnExplicitShutdown;

        string dbPath = Path.Combine(DataRoot, "smartdoc.db");
        Database = new SmartDocDatabase(dbPath);
        Database.Initialize();

        EnsureDefaultTemplate();
        string patientsRoot = Database.GetSetting("PatientsFolder") ?? Path.Combine(DataRoot, "Patients");
        string backupsRoot = Database.GetSetting("BackupsFolder") ?? Path.Combine(DataRoot, "Backups");
        string snapshotsRoot = Database.GetSetting("SnapshotsFolder") ?? Path.Combine(DataRoot, "Snapshots");
        int intervalMinutes = int.TryParse(Database.GetSetting("SnapshotIntervalMinutes"), out int m) && m > 0 ? m : 2;
        int retentionDays = int.TryParse(Database.GetSetting("SnapshotRetentionDays"), out int d) && d > 0 ? d : 30;
        int maxSnapshots = int.TryParse(Database.GetSetting("SnapshotMaxPerPatient"), out int mx) && mx > 0 ? mx : 20;

        WordService = new WordDocumentService(patientsRoot, backupsRoot);
        SnapshotMonitor = new SnapshotMonitorService(
            Database,
            patientsRoot,
            snapshotsRoot,
            TimeSpan.FromMinutes(intervalMinutes),
            retentionDays,
            maxSnapshots);
        SnapshotMonitor.Start();

        SetupTrayIcon();
        RunDailyBackupIfDue();
        _dailyBackupTimer = new DispatcherTimer { Interval = TimeSpan.FromHours(6) };
        _dailyBackupTimer.Tick += (_, _) => RunDailyBackupIfDue();
        _dailyBackupTimer.Start();

        bool startInTray = e.Args.Contains("--tray", StringComparer.OrdinalIgnoreCase);
        string? passwordHash = Database.GetSetting("AppPasswordHash");
        if (!startInTray && !string.IsNullOrWhiteSpace(passwordHash))
        {
            var login = new LoginWindow(Database);
            if (login.ShowDialog() != true)
            {
                ExitApplication();
                return;
            }
        }

        var main = new MainWindow(Database, WordService, SnapshotMonitor);
        main.Closing += (_, args) =>
        {
            if (!_isExiting)
            {
                args.Cancel = true;
                main.Hide();
            }
        };
        MainWindow = main;

        if (!startInTray)
        {
            main.Show();
        }
    }

    private void SetupTrayIcon()
    {
        var menu = new Forms.ContextMenuStrip();
        menu.Items.Add("פתח SmartDoc", null, (_, _) => ShowMainWindowFromTray());
        menu.Items.Add("יציאה", null, (_, _) => ExitApplication());

        _trayIcon = new Forms.NotifyIcon
        {
            Icon = LoadTrayIcon(),
            Text = "SmartDoc — גיבוי אוטומטי פעיל",
            ContextMenuStrip = menu,
            Visible = true
        };
        _trayIcon.DoubleClick += (_, _) => ShowMainWindowFromTray();
    }

    private static Icon LoadTrayIcon()
    {
        try
        {
            var resourceInfo = GetResourceStream(new Uri("pack://application:,,,/Assets/SmartDoc.ico"));
            if (resourceInfo?.Stream is not null)
            {
                return new Icon(resourceInfo.Stream);
            }
        }
        catch
        {
            // Fall back to executable or system icon if resource loading fails.
        }

        return Icon.ExtractAssociatedIcon(Environment.ProcessPath ?? string.Empty) ?? SystemIcons.Application;
    }

    private void ShowMainWindowFromTray()
    {
        if (MainWindow is not MainWindow main) return;

        string? passwordHash = Database.GetSetting("AppPasswordHash");
        if (!main.IsVisible && !string.IsNullOrWhiteSpace(passwordHash))
        {
            var login = new LoginWindow(Database);
            if (login.ShowDialog() != true) return;
        }

        main.Show();
        if (main.WindowState == WindowState.Minimized)
        {
            main.WindowState = WindowState.Normal;
        }
        main.Activate();
        bool previousTopmost = main.Topmost;
        main.Topmost = true;
        main.Topmost = previousTopmost;
        main.Focus();
    }

    private void StartSingleInstanceListener()
    {
        if (_showWindowEvent is null || _stopListenerEvent is null) return;

        var waitHandles = new WaitHandle[] { _showWindowEvent, _stopListenerEvent.WaitHandle };
        var listenerThread = new Thread(() =>
        {
            while (true)
            {
                int index = WaitHandle.WaitAny(waitHandles);
                if (index == 1) break; // stop requested

                Dispatcher.BeginInvoke(ShowMainWindowFromTray);
            }
        })
        {
            IsBackground = true,
            Name = "SmartDocSingleInstanceListener"
        };
        listenerThread.Start();
    }

    public void ExitApplication()
    {
        _isExiting = true;
        _dailyBackupTimer?.Stop();
        SnapshotMonitor?.Dispose();
        _stopListenerEvent?.Set();
        _showWindowEvent?.Dispose();
        _stopListenerEvent?.Dispose();
        if (_trayIcon is not null)
        {
            _trayIcon.Visible = false;
            _trayIcon.Dispose();
        }
        try { _singleInstanceMutex?.ReleaseMutex(); } catch (ApplicationException) { }
        _singleInstanceMutex?.Dispose();
        Shutdown();
    }

    private void RunDailyBackupIfDue()
    {
        string? dest = Database.GetSetting("DailyBackupFolder");
        if (string.IsNullOrWhiteSpace(dest)) return;

        string todayStr = DateTime.Today.ToString("yyyy-MM-dd");
        if (string.Equals(Database.GetSetting("LastDailyBackupDate"), todayStr, StringComparison.Ordinal))
            return;

        string patientsRoot = Database.GetSetting("PatientsFolder") ?? Path.Combine(DataRoot, "Patients");
        string templateRoot = Path.Combine(DataRoot, "Template");
        var (ok, _, _) = BackupService.CreateFullBackup(Database.DatabasePath, patientsRoot, templateRoot, dest);
        if (ok)
        {
            Database.SetSetting("LastDailyBackupDate", todayStr);
        }
    }

    private void EnsureDefaultTemplate()
    {
        string? configured = Database.GetSetting("DefaultTemplatePath");
        if (!string.IsNullOrWhiteSpace(configured) && File.Exists(configured))
            return;

        string targetTemplate = Path.Combine(DataRoot, "Template", "Clalit mushlam template.docx");
        if (!File.Exists(targetTemplate))
        {
            string[] candidates =
            [
                Path.Combine(AppContext.BaseDirectory, "template", "Clalit mushlam template.docx"),
                Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, @"..\..\..\..\..\template\Clalit mushlam template.docx")),
                @"C:\dev\SmartDoc 2\template\Clalit mushlam template.docx"
            ];

            string? source = candidates.FirstOrDefault(File.Exists);
            if (source is not null)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(targetTemplate)!);
                File.Copy(source, targetTemplate, overwrite: false);
            }
        }

        if (File.Exists(targetTemplate))
        {
            Database.SetSetting("DefaultTemplatePath", targetTemplate);
        }
    }
}
