namespace SmartDoc.Core.Models;

public sealed class PatientDocument
{
    public long Id { get; set; }
    public long PatientId { get; set; }
    public string FilePath { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
}

public sealed class DocumentSnapshot
{
    public long Id { get; set; }
    public long DocumentId { get; set; }
    public string FilePath { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
}

public sealed class EmailLog
{
    public long Id { get; set; }
    public long PatientId { get; set; }
    public string AttachedFileNames { get; set; } = string.Empty;
    public string Recipient { get; set; } = string.Empty;
    public DateTime SentAt { get; set; }
    public string Status { get; set; } = string.Empty;
}
