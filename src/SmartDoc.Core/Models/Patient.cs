using SmartDoc.Core.Utilities;

namespace SmartDoc.Core.Models;

public sealed class Patient
{
    public long Id { get; set; }
    public string IdNumber { get; set; } = string.Empty;
    public string FirstName { get; set; } = string.Empty;
    public string LastName { get; set; } = string.Empty;
    public DateOnly? Birthdate { get; set; }
    public string Phone { get; set; } = string.Empty;
    public string NormalizedPhone { get; set; } = string.Empty;
    public bool NeedsReview { get; set; }
    public string? ReviewReason { get; set; }
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }

    public string FullName => $"{FirstName} {LastName}".Trim();
    public int? Age => AgeCalculator.CalculateAge(Birthdate);
    public string BirthdateDisplay => Birthdate?.ToString("dd/MM/yyyy") ?? "חסר";
    public string AgeDisplay => Age?.ToString() ?? "—";
    public string StatusDisplay => NeedsReview || Birthdate is null
        ? (string.IsNullOrWhiteSpace(ReviewReason) ? "דורש השלמה" : ReviewReason)
        : "תקין";
}
