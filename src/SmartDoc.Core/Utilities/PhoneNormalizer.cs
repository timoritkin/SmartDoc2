using System.Text;

namespace SmartDoc.Core.Utilities;

public static class PhoneNormalizer
{
    /// <summary>
    /// Normalizes Israeli phone numbers so 972-50-1234567, +972501234567, 501234567, and 050-123-4567
    /// all normalize to 0501234567 for consistent matching and search.
    /// Non-Israeli or short legacy numbers have non-digits stripped.
    /// </summary>
    public static string Normalize(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;

        var sb = new StringBuilder(raw.Length);
        foreach (char c in raw)
        {
            if (char.IsDigit(c)) sb.Append(c);
        }

        string digits = sb.ToString();
        if (digits.Length == 0) return string.Empty;

        if (digits.StartsWith("972", StringComparison.Ordinal) && digits.Length >= 11)
        {
            digits = "0" + digits[3..];
        }
        else if (digits.Length == 9 && digits[0] is '5' or '2' or '3' or '4' or '8' or '9' or '7')
        {
            digits = "0" + digits;
        }

        return digits;
    }

    /// <summary>
    /// Normalizes a partial phone search query (e.g. "972546" -> "0546") so prefix searches match stored NormalizedPhone.
    /// </summary>
    public static string NormalizeSearchQuery(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;

        var sb = new StringBuilder(raw.Length);
        foreach (char c in raw)
        {
            if (char.IsDigit(c)) sb.Append(c);
        }

        string digits = sb.ToString();
        if (digits.StartsWith("972", StringComparison.Ordinal) && digits.Length > 3)
        {
            digits = "0" + digits[3..];
        }

        return digits;
    }
}
