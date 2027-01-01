using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace SmartDoc.SnapshotPoc;

/// <summary>
/// P/Invoke helpers for attaching to a running COM object (GetActiveObject was removed in .NET Core/.NET 5+).
/// </summary>
[SupportedOSPlatform("windows")]
internal static class ComActiveObjectHelper
{
    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid rclsid, IntPtr pvReserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    [DllImport("ole32.dll", PreserveSig = false)]
    private static extern void CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    public static object? TryGetActiveObject(string progId)
    {
        try
        {
            CLSIDFromProgID(progId, out var clsid);
            GetActiveObject(ref clsid, IntPtr.Zero, out var obj);
            return obj;
        }
        catch (COMException)
        {
            return null;
        }
    }
}
