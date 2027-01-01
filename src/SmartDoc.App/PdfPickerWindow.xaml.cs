using System.Windows;
using SmartDoc.Core.Models;
using SmartDoc.Core.Services;

namespace SmartDoc.App;

public partial class PdfPickerWindow : Window
{
    public List<PdfFileItem> SelectedPdfs { get; private set; } = [];

    public PdfPickerWindow(string pdfFolder, Patient patient)
    {
        InitializeComponent();
        HeaderText.Text = $"בחר קבצי PDF לצירוף עבור {patient.FullName} (התאמות מוצגות בראש הרשימה):";
        PdfBrowser.Configure(pdfFolder, patient, enableMultiSelect: true);
        Closed += (_, _) => PdfBrowser.Dispose();
    }

    private void AttachButton_Click(object sender, RoutedEventArgs e)
    {
        SelectedPdfs = PdfBrowser.GetSelectedFiles();
        DialogResult = true;
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
