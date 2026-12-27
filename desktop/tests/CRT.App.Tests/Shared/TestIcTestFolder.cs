using System.Runtime.CompilerServices;
using CRT;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// *** EVERY TEST PROCESS WRITES ITS IC TESTS' VECTORS INTO A FOLDER OF ITS OWN (code review,
// 2026-12-07). *** An IC test writes its vectors to AppConfig.IcTestFolder - the user's real
// app data folder since that day. Set before any test runs, as the assembly loads, and taken away
// as the process ends - as TestScopeCaptures does. Compiled into all three App test projects.
// ###########################################################################################
internal static class TestIcTestFolder
{
    internal static string Folder { get; } = Path.Combine(Path.GetTempPath(), "crt-tests-ic-tests-" + Guid.NewGuid().ToString("N"));

#pragma warning disable CA2255 // A module initializer is meant for libraries' own set-up; here it is the one moment before every test.
    [ModuleInitializer]
#pragma warning restore CA2255
    internal static void UseOwnFolder()
    {
        AppConfig.IcTestFolderForTests = TestIcTestFolder.Folder;

        AppDomain.CurrentDomain.ProcessExit += (_, _) =>
        {
            try
            {
                if (Directory.Exists(TestIcTestFolder.Folder))
                {
                    Directory.Delete(TestIcTestFolder.Folder, recursive: true);
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Left in the temporary folder, which the system tidies.
            }
        };
    }
}
