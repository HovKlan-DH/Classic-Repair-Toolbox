using System.Security.Cryptography;
using System.Text;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Data;

// Owner request, 2026-12-13: "always do this clean-up, so only files mapped are being kept" - the
// desktop CRT's orphan and non-used file cleanup, on the phone always on, failing closed as it does.
public sealed class CacheCleanupTests : IDisposable
{
    private static readonly string OrphanSha256 = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes("a picture an older board file named")));

    private readonly TempFolder cache = new();

    // Every file in the cache counts as written before the run, unless a test says otherwise.
    private static DateTime AfterEverything => DateTime.UtcNow.AddMinutes(1);

    public CacheCleanupTests()
    {
        this.Write(DataClient.MainCopyName, Fixtures.MainJson());
        this.Write(DataClient.MainCopyName + DataClient.EtagSuffix, "\"v1\"");
        this.Write(DataClient.BoardCopyName(Fixtures.BoardId), Fixtures.BoardJson());
        this.Write(DataClient.BoardCopyName(Fixtures.BoardId) + DataClient.EtagSuffix, "\"b1\"");

        // The board names its files by one checksum, with these extensions.
        foreach (string name in new[] { "x.png", "x.pdf", "x.txt" })
            this.Write(DataTree.StoredFilePath(Fixtures.ImageSha256, name), "bytes");
    }

    public void Dispose() => this.cache.Dispose();

    private string PathOf(string cachePath) => Path.Combine([this.cache.Path, .. cachePath.Split('/')]);

    private void Write(string cachePath, string content)
    {
        string path = this.PathOf(cachePath);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, content);
    }

    private string[] Kept() =>
        this.cache.AllFiles().Select(path => Path.GetRelativePath(this.cache.Path, path).Replace('\\', '/')).Order(StringComparer.Ordinal).ToArray();

    private string[] Mapped() =>
    [
        .. new[]
        {
            DataTree.StoredFilePath(Fixtures.ImageSha256, "x.pdf"),
            DataTree.StoredFilePath(Fixtures.ImageSha256, "x.png"),
            DataTree.StoredFilePath(Fixtures.ImageSha256, "x.txt"),
            DataClient.BoardCopyName(Fixtures.BoardId),
            DataClient.BoardCopyName(Fixtures.BoardId) + DataClient.EtagSuffix,
            DataClient.MainCopyName,
            DataClient.MainCopyName + DataClient.EtagSuffix,
        }.Order(StringComparer.Ordinal),
    ];

    [Fact]
    public void Only_the_main_file_the_saved_boards_and_the_files_they_name_are_kept()
    {
        string orphan = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png");
        string unlisted = DataClient.BoardCopyName("Commodore/C64/gone from the list");
        this.Write(orphan, "an older board file named this");
        this.Write(unlisted, Fixtures.BoardJson());
        this.Write(DataTree.StoredFilePath(Fixtures.ImageSha256, "x.png") + ".part", "a download never finished");
        this.Write("something else.txt", "not the data's");

        CacheCleanup.Result result = CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything);

        Assert.Equal(this.Mapped(), this.Kept());
        Assert.Equal(4, result.Files);
        Assert.Equal(new FileInfo(this.PathOf(DataClient.BoardCopyName(Fixtures.BoardId))).Length + 30 + 25 + 14, result.Bytes);

        // The unlisted board's folder goes with its file; the store's folders stay, even empty.
        Assert.False(Directory.Exists(Path.GetDirectoryName(this.PathOf(unlisted))));
        Assert.True(Directory.Exists(Path.GetDirectoryName(this.PathOf(orphan))));
    }

    // *** FAIL CLOSED. *** A list that will not read names an unknown set of files, not none.
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("{\"formatVersion\":")]
    [InlineData("{}")]
    [InlineData("{\"formatVersion\":2,\"boards\":[]}")]
    public void Nothing_is_deleted_without_a_main_file_that_reads(string? mainFile)
    {
        if (mainFile is null)
            File.Delete(this.PathOf(DataClient.MainCopyName));
        else
            this.Write(DataClient.MainCopyName, mainFile);

        this.Write(DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png"), "an orphan");
        int before = this.cache.AllFiles().Length;

        Assert.Equal(new CacheCleanup.Result(0, 0), CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything));
        Assert.Equal(before, this.cache.AllFiles().Length);
    }

    [Theory]
    [InlineData("")]
    [InlineData("{\"formatVersion\":1,\"files\":[")]
    [InlineData("{\"files\":[]}")]
    public void Nothing_is_deleted_when_a_listed_boards_saved_file_will_not_read(string boardFile)
    {
        this.Write(DataClient.BoardCopyName(Fixtures.BoardId), boardFile);
        this.Write(DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png"), "an orphan");
        int before = this.cache.AllFiles().Length;

        Assert.Equal(new CacheCleanup.Result(0, 0), CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything));
        Assert.Equal(before, this.cache.AllFiles().Length);
    }

    // A board the main file lists but this phone never opened has no file here - nothing of it to
    // keep, and no reason to stop.
    [Fact]
    public void A_listed_board_never_opened_stops_nothing()
    {
        Assert.DoesNotContain(this.cache.AllFiles(), path => path.Contains(DataClient.BoardCopyName("Commodore/C64/250469").Split('/')[1], StringComparison.Ordinal));
        this.Write(DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png"), "an orphan");

        Assert.Equal(1, CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything).Files);
    }

    // *** NOTHING WRITTEN JUST BEFORE OR DURING THE RUN. *** A download writing its part, or a
    // board file saved after the map was made, is newer than the map: kept, and judged next time.
    [Fact]
    public void A_file_written_since_the_run_began_is_kept_until_the_next()
    {
        string old = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png");
        string downloading = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "new.png") + ".part";
        this.Write(old, "an orphan from last week");
        this.Write(downloading, "half a download");
        File.SetLastWriteTimeUtc(this.PathOf(old), DateTime.UtcNow.AddDays(-7));
        DateTime runBegan = DateTime.UtcNow.AddMinutes(-1);

        Assert.Equal(1, CacheCleanup.Run(this.cache.Path, runBegan).Files);
        Assert.False(File.Exists(this.PathOf(old)));
        Assert.True(File.Exists(this.PathOf(downloading)));

        Assert.Equal(1, CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything).Files);
        Assert.False(File.Exists(this.PathOf(downloading)));
    }

    // On the phone, a run keeps what was written in the 5 minutes before it.
    [Fact]
    public void The_phones_run_keeps_what_was_written_in_the_last_five_minutes()
    {
        string recent = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "recent.png");
        string older = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "older.pdf");
        this.Write(recent, "written a minute ago");
        this.Write(older, "written six minutes ago");
        File.SetLastWriteTimeUtc(this.PathOf(recent), DateTime.UtcNow.AddMinutes(-1));
        File.SetLastWriteTimeUtc(this.PathOf(older), DateTime.UtcNow.AddMinutes(-6));

        Assert.Equal(1, CacheCleanup.Run(this.cache.Path).Files);
        Assert.True(File.Exists(this.PathOf(recent)));
        Assert.False(File.Exists(this.PathOf(older)));
    }

    // "Written from then on" includes then - a file or a folder alike.
    [Fact]
    public void A_file_or_folder_written_the_moment_the_run_began_is_kept()
    {
        DateTime yesterday = DateTime.UtcNow.AddDays(-1);
        var runBegan = new DateTime(yesterday.Ticks - (yesterday.Ticks % TimeSpan.TicksPerSecond), DateTimeKind.Utc);
        string orphan = DataTree.StoredFilePath(CacheCleanupTests.OrphanSha256, "old.png");
        string folder = this.PathOf("boards/made then");
        this.Write(orphan, "an orphan");
        File.SetLastWriteTimeUtc(this.PathOf(orphan), runBegan);
        Directory.CreateDirectory(folder);
        Directory.SetCreationTimeUtc(folder, runBegan);
        Assert.Equal(runBegan, File.GetLastWriteTimeUtc(this.PathOf(orphan)));
        Assert.Equal(runBegan, Directory.GetCreationTimeUtc(folder));

        Assert.Equal(0, CacheCleanup.Run(this.cache.Path, runBegan).Files);
        Assert.True(File.Exists(this.PathOf(orphan)));
        Assert.True(Directory.Exists(folder));
    }

    // An empty folder made since the run began is one a download is about to write into.
    [Fact]
    public void An_empty_folder_made_since_the_run_began_is_kept_until_the_next()
    {
        string folder = this.PathOf("boards/a download is about to write here");
        Directory.CreateDirectory(folder);

        CacheCleanup.Run(this.cache.Path, DateTime.UtcNow.AddMinutes(-1));
        Assert.True(Directory.Exists(folder));

        CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything);
        Assert.False(Directory.Exists(folder));
    }

    // Every folder a deleted file leaves empty goes, the deepest first - a folder is only empty
    // once the one inside it has gone.
    [Fact]
    public void Folders_left_empty_go_from_the_deepest_up()
    {
        this.Write("boards/gone/deeper/deepest/board.json", "a file no list names");

        Assert.Equal(1, CacheCleanup.Run(this.cache.Path, CacheCleanupTests.AfterEverything).Files);

        Assert.False(Directory.Exists(this.PathOf("boards/gone")));
        Assert.True(Directory.Exists(this.PathOf("boards")));
    }

    [Fact]
    public void A_phone_with_no_data_yet_has_nothing_to_clean()
    {
        string none = Path.Combine(this.cache.Path, "not made yet");

        Assert.Equal(new CacheCleanup.Result(0, 0), CacheCleanup.Run(none, CacheCleanupTests.AfterEverything));
    }
}
