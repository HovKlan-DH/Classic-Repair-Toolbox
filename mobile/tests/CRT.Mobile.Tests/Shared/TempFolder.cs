namespace CRT.Mobile.Tests.Shared;

// A folder of its own for one test, deleted with everything in it afterwards.
internal sealed class TempFolder : IDisposable
{
    public TempFolder()
    {
        this.Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "crt-mobile-tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(this.Path);
    }

    public string Path { get; }

    public string[] AllFiles() => Directory.GetFiles(this.Path, "*", SearchOption.AllDirectories);

    // A component panel starts downloading its thumbnails as it opens, and a test that is done
    // with it may end before the download does: a file written into the folder as it was being
    // deleted failed 1 run in 8 with "Directory not empty" (2026-12-11). So the deleting is tried
    // again for a moment, until that last write is done.
    public void Dispose()
    {
        for (int attempt = 1; ; attempt++)
        {
            try
            {
                if (Directory.Exists(this.Path))
                    Directory.Delete(this.Path, recursive: true);

                return;
            }
            catch (IOException) when (attempt < 20)
            {
                Thread.Sleep(50);
            }
        }
    }
}
