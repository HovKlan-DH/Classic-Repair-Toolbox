namespace ClassicRepairToolbox.Tests;

// A throwaway directory for tests that touch the filesystem. Everything the suite writes goes
// under one of these and is deleted afterwards, so no test ever reaches the real data root or
// the user's AppData folder.
//
// Note on logging: Handlers.Logger writes nothing until Logger.Initialize() is called, and no
// test calls it. That is why the Logger.Warning(...) calls inside the classes under test are
// inert here - do NOT call Logger.Initialize() from a test, or the suite starts writing to the
// user's real log file.
public sealed class TempWorkspace : IDisposable
{
    public string Root { get; }

    public TempWorkspace()
    {
        this.Root = Path.Combine(TempWorkspace.RealTempPath, "crt-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(this.Root);
    }

    // The temporary folder with every link along it followed. On macOS it is /var/folders/..., and /var is a link
    // to /private/var, so the classes that resolve links (RealPathResolver, ExternalTargetLauncher) handed a
    // workspace path back as /private/var/... and the tests comparing it with the path they built failed on a Mac
    // with nothing wrong (2026-12-09, the first run on one). Followed by the platform's own calls, never by the
    // classes under test. Windows' and Linux's temporary folders are no link, so nothing changes there. A test making
    // its own folder under the temporary one starts from RealTempPath too. A link that cannot be read leaves the
    // folder as given (code review, 2026-12-10): the Lazy would keep the exception, and every workspace of the run fail.
    public static string RealTempPath => TempWorkspace.RealTempFolder.Value;

    private static readonly Lazy<string> RealTempFolder = new(() =>
    {
        string temp = Path.GetFullPath(Path.GetTempPath());

        try
        {
            return TempWorkspace.RealPathOf(temp);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            return temp;
        }
    });

    // More links followed than this along one path is a circle - Linux's own limit (ELOOP).
    private const int MostLinksFollowed = 40;

    // `path` with every link along it followed, as realpath(3) follows them: the first part that is a link gives way to its
    // target - read from the folder holding the link when it is relative - and the walk starts again from the root, so a
    // link INSIDE a link's target is followed too (code review, 2026-12-10: one pass over the path as written left it). A
    // part that does not exist yet is kept as written, with what follows it. Links in a circle are an IOException.
    internal static string RealPathOf(string path)
    {
        string current = Path.GetFullPath(path);

        for (int followed = 0; followed <= TempWorkspace.MostLinksFollowed; followed++)
        {
            if (TempWorkspace.FirstLinkFollowed(current) is not { } next)
            {
                return current;
            }

            current = next;
        }

        throw new IOException($"More than {TempWorkspace.MostLinksFollowed} links along {path} - links in a circle");
    }

    // `path` with its first link followed - null when no part of it is a link, up to a part that does not exist.
    private static string? FirstLinkFollowed(string path)
    {
        string root = Path.GetPathRoot(path)!;
        string[] parts = path[root.Length..].Split(Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
        string walked = root;

        for (int index = 0; index < parts.Length; index++)
        {
            walked = Path.Combine(walked, parts[index]);

            string? target;
            try
            {
                target = new DirectoryInfo(walked).LinkTarget;
            }
            catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
            {
                return null;
            }

            if (target is not null)
            {
                string followed = Path.GetFullPath(target, Path.GetDirectoryName(walked)!);
                return Path.Combine([followed, .. parts[(index + 1)..]]);
            }

            if (!Directory.Exists(walked) && !File.Exists(walked))
            {
                return null;
            }
        }

        return null;
    }

    /// <summary>Absolute path inside the workspace. Parent directories are created.</summary>
    public string Path_(params string[] parts)
    {
        string full = System.IO.Path.Combine(new[] { this.Root }.Concat(parts).ToArray());
        string? directory = System.IO.Path.GetDirectoryName(full);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        return full;
    }

    /// <summary>Writes a file inside the workspace and returns its absolute path.</summary>
    public string WriteFile(string relativePath, string content)
    {
        string full = this.Path_(relativePath);
        File.WriteAllText(full, content);
        return full;
    }

    public string ReadFile(string relativePath) => File.ReadAllText(this.Path_(relativePath));

    public void Dispose()
    {
        try
        {
            if (Directory.Exists(this.Root))
            {
                Directory.Delete(this.Root, recursive: true);
            }
        }
        catch
        {
            // A leftover temp folder is not worth failing a test run over.
        }
    }
}
