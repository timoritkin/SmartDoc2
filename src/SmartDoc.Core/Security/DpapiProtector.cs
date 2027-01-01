using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;

namespace SmartDoc.Core.Security;

[SupportedOSPlatform("windows")]
public static class DpapiProtector
{
    public static string Protect(string plainText)
    {
        if (string.IsNullOrEmpty(plainText)) return string.Empty;
        byte[] data = Encoding.UTF8.GetBytes(plainText);
        byte[] protectedData = ProtectedData.Protect(data, null, DataProtectionScope.CurrentUser);
        return Convert.ToBase64String(protectedData);
    }

    public static string Unprotect(string protectedBase64)
    {
        if (string.IsNullOrEmpty(protectedBase64)) return string.Empty;
        byte[] protectedData = Convert.FromBase64String(protectedBase64);
        byte[] data = ProtectedData.Unprotect(protectedData, null, DataProtectionScope.CurrentUser);
        return Encoding.UTF8.GetString(data);
    }
}
