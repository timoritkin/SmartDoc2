using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using SmartDoc.Core.Models;
using SmartDoc.Core.Utilities;

namespace SmartDoc.App;

public partial class PatientDialog : Window
{
    private static readonly string[] DateFormats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "dd.MM.yyyy", "d.M.yyyy"];

    public Patient ResultPatient { get; }

    public PatientDialog(Patient? existing = null, bool isNewFromAppointment = false)
    {
        InitializeComponent();

        if (existing is not null)
        {
            HeaderText.Text = isNewFromAppointment ? "קליטת מטופל חדש מהיומן" : "עריכת פרטי מטופל";
            Title = isNewFromAppointment ? $"קליטת מטופל - {existing.FullName}" : $"עריכת מטופל - {existing.FullName}";
            ResultPatient = new Patient
            {
                Id = existing.Id,
                IdNumber = existing.IdNumber,
                FirstName = existing.FirstName,
                LastName = existing.LastName,
                Birthdate = existing.Birthdate,
                Phone = existing.Phone,
                NeedsReview = existing.NeedsReview,
                ReviewReason = existing.ReviewReason,
                CreatedAt = existing.CreatedAt,
                UpdatedAt = existing.UpdatedAt
            };

            IdNumberBox.Text = existing.IdNumber;
            FirstNameBox.Text = existing.FirstName;
            LastNameBox.Text = existing.LastName;
            BirthdateBox.Text = existing.Birthdate?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? string.Empty;
            PhoneBox.Text = existing.Phone;

            if (isNewFromAppointment && existing.Birthdate is null)
            {
                BirthdateBox.BorderBrush = System.Windows.Media.Brushes.DarkOrange;
                BirthdateBox.BorderThickness = new Thickness(2);
                BirthdateBox.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(255, 251, 235));
            }
        }
        else
        {
            ResultPatient = new Patient();
        }

        UpdateAgePreview();
        Loaded += (_, _) =>
        {
            if (isNewFromAppointment && existing?.Birthdate is null) BirthdateBox.Focus();
            else FirstNameBox.Focus();
        };
    }

    private void BirthdateBox_TextChanged(object sender, TextChangedEventArgs e) => UpdateAgePreview();

    private void UpdateAgePreview()
    {
        if (TryParseBirthdate(BirthdateBox.Text, out var date, out _) && date is not null)
        {
            int? age = AgeCalculator.CalculateAge(date);
            AgePreviewText.Text = age is not null ? $"גיל: {age}" : "גיל: לא תקין";
        }
        else
        {
            AgePreviewText.Text = "גיל: —";
        }
    }

    private void SaveButton_Click(object sender, RoutedEventArgs e)
    {
        ErrorText.Visibility = Visibility.Collapsed;

        string firstName = FirstNameBox.Text.Trim();
        string lastName = LastNameBox.Text.Trim();
        string idNumber = IdNumberBox.Text.Trim();
        string phone = PhoneBox.Text.Trim();

        if (string.IsNullOrWhiteSpace(firstName) || string.IsNullOrWhiteSpace(lastName))
        {
            ShowError("נא למלא שם פרטי ושם משפחה.");
            return;
        }

        if (!TryParseBirthdate(BirthdateBox.Text, out var birthdate, out string? dateError) || birthdate is null)
        {
            ShowError(dateError ?? "נא להזין תאריך לידה תקין בפורמט dd/MM/yyyy.");
            return;
        }

        ResultPatient.IdNumber = idNumber;
        ResultPatient.FirstName = firstName;
        ResultPatient.LastName = lastName;
        ResultPatient.Birthdate = birthdate;
        ResultPatient.Phone = phone;
        ResultPatient.NeedsReview = false;
        ResultPatient.ReviewReason = null;

        DialogResult = true;
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e) => DialogResult = false;

    private static bool TryParseBirthdate(string raw, out DateOnly? parsed, out string? error)
    {
        parsed = null;
        error = null;
        string trimmed = raw.Trim();
        if (string.IsNullOrEmpty(trimmed))
        {
            error = "תאריך לידה הוא שדה חובה.";
            return false;
        }

        if (!DateOnly.TryParseExact(trimmed, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
        {
            error = "פורמט תאריך לידה לא תקין. יש להזין יום/חודש/שנה (למשל 12/01/1998).";
            return false;
        }

        var today = DateOnly.FromDateTime(DateTime.Today);
        if (date > today)
        {
            error = "תאריך הלידה לא יכול להיות בעתיד.";
            return false;
        }

        if (date.Year < 1900)
        {
            error = "שנת הלידה אינה תקינה.";
            return false;
        }

        parsed = date;
        return true;
    }

    private void ShowError(string msg)
    {
        ErrorText.Text = msg;
        ErrorText.Visibility = Visibility.Visible;
    }
}
