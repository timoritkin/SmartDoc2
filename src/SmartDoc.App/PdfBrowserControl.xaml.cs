using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class PdfBrowserControl : UserControl, IDisposable
{
    private string _folderPath = string.Empty;
    private Patient? _prioritizePatient;
    private FileSystemWatcher? _watcher;
    private readonly DispatcherTimer _debounceTimer;
    private bool _webViewReady;
    private string? _pendingPreviewPath;

    public PdfBrowserControl()
    {
        InitializeComponent();
        _debounceTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(400) };
        _debounceTimer.Tick += (_, _) =>
        {
            _debounceTimer.Stop();
            RefreshList();
        };

        Loaded += PdfBrowserControl_Loaded;
    }

    public void Configure(string folderPath, Patient? prioritizeForPatient = null, bool enableMultiSelect = false)
    {
        _folderPath = folderPath;
        _prioritizePatient = prioritizeForPatient;
        SelectColumn.Visibility = enableMultiSelect ? Visibility.Visible : Visibility.Collapsed;
        SetupWatcher();
        RefreshList();
    }

    public List<PdfFileItem> GetSelectedFiles()
    {
        if (PdfGrid.ItemsSource is IEnumerable<PdfFileItem> items)
        {
            return items.Where(i => i.IsSelected).ToList();
        }
        return [];
    }

    public void RefreshList()
    {
        var selectedPaths = GetSelectedFiles().Select(f => f.FullPath).ToHashSet(StringComparer.OrdinalIgnoreCase);

        var (accessible, files, error) = PdfFolderService.ListPdfs(_folderPath, SearchBox.Text, _prioritizePatient);
        if (!accessible)
        {
            FolderErrorText.Text = error ?? "תיקיית ה-PDF אינה נגישה.";
            FolderErrorBanner.Visibility = Visibility.Visible;
            PdfGrid.ItemsSource = null;
            return;
        }

        FolderErrorBanner.Visibility = Visibility.Collapsed;
        foreach (var f in files)
        {
            if (selectedPaths.Contains(f.FullPath))
            {
                f.IsSelected = true;
            }
        }
        PdfGrid.ItemsSource = files;
    }

    private async void PdfBrowserControl_Loaded(object sender, RoutedEventArgs e)
    {
        if (_webViewReady) return;
        try
        {
            await PdfWebView.EnsureCoreWebView2Async();
            _webViewReady = true;
            if (_pendingPreviewPath is not null)
            {
                ShowPdf(_pendingPreviewPath);
            }
        }
        catch (Exception ex)
        {
            EmptyPreviewText.Text = $"רכיב תצוגת PDF (WebView2) אינו זמין:\n{ex.Message}";
        }
    }

    private void SetupWatcher()
    {
        _watcher?.Dispose();
        _watcher = null;

        if (string.IsNullOrWhiteSpace(_folderPath) || !Directory.Exists(_folderPath))
            return;

        try
        {
            _watcher = new FileSystemWatcher(_folderPath, "*.pdf")
            {
                NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.Size,
                IncludeSubdirectories = false,
                EnableRaisingEvents = true
            };
            _watcher.Created += OnFolderChanged;
            _watcher.Changed += OnFolderChanged;
            _watcher.Deleted += OnFolderChanged;
            _watcher.Renamed += OnFolderChanged;
        }
        catch { }
    }

    private void OnFolderChanged(object sender, FileSystemEventArgs e)
    {
        Dispatcher.BeginInvoke(() =>
        {
            _debounceTimer.Stop();
            _debounceTimer.Start();
        });
    }

    private void SearchBox_TextChanged(object sender, TextChangedEventArgs e) => RefreshList();

    private void RefreshButton_Click(object sender, RoutedEventArgs e) => RefreshList();

    private void PdfGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (PdfGrid.SelectedItem is PdfFileItem item && File.Exists(item.FullPath))
        {
            ShowPdf(item.FullPath);
        }
    }

    private void ShowPdf(string fullPath)
    {
        PreviewTitleText.Text = Path.GetFileName(fullPath);
        PrintButton.IsEnabled = _webViewReady;

        if (!_webViewReady)
        {
            _pendingPreviewPath = fullPath;
            return;
        }

        _pendingPreviewPath = null;
        EmptyPreviewText.Visibility = Visibility.Collapsed;
        PdfWebView.Visibility = Visibility.Visible;
        PdfWebView.CoreWebView2.Navigate(new Uri(fullPath).AbsoluteUri);
    }

    private void PrintButton_Click(object sender, RoutedEventArgs e)
    {
        if (_webViewReady && PdfWebView.CoreWebView2 is not null)
        {
            PdfWebView.CoreWebView2.ShowPrintUI();
        }
    }

    public void Dispose()
    {
        _debounceTimer.Stop();
        _watcher?.Dispose();
    }
}
