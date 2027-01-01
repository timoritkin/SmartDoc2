namespace SmartDoc.Core.Utilities;

public static class AgeCalculator
{
    /// <summary>
    /// Calculates completed years of age as of <paramref name="asOf"/> (defaults to today).
    /// Returns null if <paramref name="birthdate"/> is null or in the future.
    /// </summary>
    public static int? CalculateAge(DateOnly? birthdate, DateOnly? asOf = null)
    {
        if (birthdate is null) return null;

        var today = asOf ?? DateOnly.FromDateTime(DateTime.Today);
        if (birthdate.Value > today) return null;

        int age = today.Year - birthdate.Value.Year;
        if (birthdate.Value.AddYears(age) > today)
        {
            age--;
        }

        return age;
    }
}
