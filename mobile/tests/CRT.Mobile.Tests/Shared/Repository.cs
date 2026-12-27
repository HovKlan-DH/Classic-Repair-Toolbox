using System.Runtime.CompilerServices;

namespace CRT.Mobile.Tests.Shared;

// The app's own files, for the tests that hold something in the app to them.
internal static class Repository
{
    // The app's folder, mobile/ in the repository, found from this file's place in it.
    public static string Root([CallerFilePath] string here = "")
    {
        for (string? folder = Path.GetDirectoryName(here); folder is not null; folder = Path.GetDirectoryName(folder))
        {
            if (File.Exists(Path.Combine(folder, "CRT-Mobile.slnx")))
                return folder;
        }

        throw new InvalidOperationException($"No CRT-Mobile.slnx above {here}.");
    }

    // A file's path from the app's folder ("src/CRT.Mobile.iOS/Info.plist").
    public static string PathOf(string path) => Path.Combine(Repository.Root(), path);
}
