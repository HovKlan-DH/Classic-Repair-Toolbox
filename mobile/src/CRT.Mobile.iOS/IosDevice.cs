using System.Runtime.InteropServices;
using CRT.Mobile.Data;
using ObjCRuntime;
using UIKit;

namespace CRT.Mobile.iOS;

// ###########################################################################################
// WHICH iPHONE OR iPAD, AND WHICH iOS - for the feedback mail's "Hardware:" and "OS:" lines
// (Data/ThisDevice; owner request, 2026-12-17). The model code is uname's machine ("iPhone14,4"
// on an iPhone 13 mini) - in the simulator the Mac's ("arm64"), so there the simulated model's,
// which iOS hands the app as SIMULATOR_MODEL_IDENTIFIER (uname is asked there too, so the
// simulator runs the phone's call). Should uname not answer, iOS's own word for it ("iPhone",
// "iPad") - the start never stops over it. iOS's version is UIDevice's, as Settings > General >
// About shows it ("26.6.2", or "26.6" without a third number).
// ###########################################################################################
internal static class IosDevice
{
    // Darwin's struct utsname: five fields of 256 characters, the machine the last.
    private const int FieldLength = 256;
    private const int MachineOffset = 4 * IosDevice.FieldLength;

    public static void Tell()
    {
        string? machine = IosDevice.Machine();

        ThisDevice.ModelCode = machine is "arm64" or "x86_64" && Environment.GetEnvironmentVariable("SIMULATOR_MODEL_IDENTIFIER") is { Length: > 0 } simulated
            ? simulated
            : machine is { Length: > 0 } ? machine : UIDevice.CurrentDevice.Model;
        ThisDevice.OsVersion = UIDevice.CurrentDevice.SystemVersion;
    }

    private static string? Machine()
    {
        IntPtr fields = Marshal.AllocHGlobal(5 * IosDevice.FieldLength);

        try
        {
            return IosDevice.Uname(fields) == 0 ? Marshal.PtrToStringUTF8(fields + IosDevice.MachineOffset) : null;
        }
        catch (Exception e) when (e is DllNotFoundException or EntryPointNotFoundException)
        {
            return null;
        }
        finally
        {
            Marshal.FreeHGlobal(fields);
        }
    }

    // DllImport, not LibraryImport: that needs unsafe code allowed in the whole project, and an
    // int and a pointer need no marshalling either way.
    [DllImport(Constants.libSystemLibrary, EntryPoint = "uname")]
    private static extern int Uname(IntPtr fields);
}
