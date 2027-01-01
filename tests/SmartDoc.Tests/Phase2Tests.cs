using SmartDoc.Core.Data;
using SmartDoc.Core.Models;
using SmartDoc.Core.Security;
using SmartDoc.Core.Utilities;
using Xunit;

namespace SmartDoc.Tests;

public class Phase2Tests : IDisposable
{
    private readonly string _tempDbPath;
    private readonly SmartDocDatabase _db;

    public Phase2Tests()
    {
        _tempDbPath = Path.Combine(Path.GetTempPath(), $"smartdoc_test_{Guid.NewGuid():N}.db");
        _db = new SmartDocDatabase(_tempDbPath);
        _db.Initialize();
    }

    public void Dispose()
    {
        if (File.Exists(_tempDbPath))
        {
            try { File.Delete(_tempDbPath); } catch { }
        }
    }

    [Theory]
    [InlineData("1998-01-12", "2026-12-25", 28)]
    [InlineData("1998-01-12", "2027-01-12", 29)]
    [InlineData("1998-01-12", "2027-01-11", 28)]
    public void AgeCalculator_ComputesExactYears(string birthStr, string asOfStr, int expectedAge)
    {
        var birth = DateOnly.Parse(birthStr);
        var asOf = DateOnly.Parse(asOfStr);
        Assert.Equal(expectedAge, AgeCalculator.CalculateAge(birth, asOf));
    }

    [Fact]
    public void AgeCalculator_FutureDate_ReturnsNull()
    {
        var future = DateOnly.FromDateTime(DateTime.Today.AddDays(1));
        Assert.Null(AgeCalculator.CalculateAge(future));
    }

    [Theory]
    [InlineData("054-688-5652", "0546885652")]
    [InlineData("972-54-6885652", "0546885652")]
    [InlineData("+972546885652", "0546885652")]
    [InlineData("546885652", "0546885652")]
    public void PhoneNormalizer_NormalizesFormats(string input, string expected)
    {
        Assert.Equal(expected, PhoneNormalizer.Normalize(input));
    }

    [Fact]
    public void PasswordHasher_VerifiesCorrectAndRejectsWrong()
    {
        string hash = PasswordHasher.HashPassword("Test1234!");
        Assert.True(PasswordHasher.VerifyPassword("Test1234!", hash));
        Assert.False(PasswordHasher.VerifyPassword("WrongPass", hash));
    }

    [Fact]
    public void Database_AddSearchAndUpdatePatient_WorksWithHebrewAndNormalizedPhone()
    {
        long id1 = _db.AddPatient(new Patient
        {
            IdNumber = "123456789",
            FirstName = "ישראל",
            LastName = "ישראלי",
            Birthdate = new DateOnly(1998, 1, 12),
            Phone = "054-6885652"
        });

        long id2 = _db.AddPatient(new Patient
        {
            IdNumber = "987654321",
            FirstName = "דנה",
            LastName = "כהן",
            Birthdate = null,
            Phone = "050-1112222",
            NeedsReview = true,
            ReviewReason = "חסר תאריך לידה"
        });

        Assert.True(id1 > 0 && id2 > 0);

        // Search by partial Hebrew name
        var byName = _db.SearchPatients("ישרא");
        Assert.Single(byName);
        Assert.Equal("ישראל ישראלי", byName[0].FullName);

        // Search by normalized phone (972 format finds 054 format)
        var byPhone = _db.SearchPatients("97254688");
        Assert.Single(byPhone);
        Assert.Equal(id1, byPhone[0].Id);

        // Search by partial ID
        var byId = _db.SearchPatients("98765");
        Assert.Single(byId);
        Assert.Equal(id2, byId[0].Id);

        // Filter NeedsReview
        var reviewList = _db.SearchPatients(onlyNeedsReview: true);
        Assert.Single(reviewList);
        Assert.Equal(id2, reviewList[0].Id);

        // Update patient 2 with birthdate and clear NeedsReview
        var p2 = _db.GetPatientById(id2)!;
        p2.Birthdate = new DateOnly(1990, 5, 20);
        p2.NeedsReview = false;
        p2.ReviewReason = null;
        _db.UpdatePatient(p2);

        Assert.Empty(_db.SearchPatients(onlyNeedsReview: true));
    }
}
