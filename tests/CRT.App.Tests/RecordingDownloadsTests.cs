using Handlers.DataHandling;
using Handlers.OnlineHandling;

namespace ClassicRepairToolbox.Tests;

// Which oscilloscope recordings a data check downloads, and from where (RecordingDownloads): those the board files name, by
// their checksums, beside the files the manifest lists - and nothing else.
public sealed class RecordingDownloadsTests
{
    private static readonly string Sha = new('a', 64);
    private static readonly string OtherSha = new('b', 64);

    private static readonly List<DataFileEntry> Manifest =
    [
        new() { File = "odd.txt", Checksum = Sha, Url = "https://example.org/elsewhere" },
        new() { File = "MiniPro/IC tests/7400.json", Checksum = Sha, Url = "https://example.org/app-data-v4/Data/MiniPro/IC%20tests/7400.json" },
    ];

    private static BoardDocument.StoredFileRow File(string name, string sha) => new() { Name = name, Sha256 = sha, Size = 5 };

    [Fact]
    public void A_recording_is_fetched_by_its_checksum_where_the_manifests_files_are()
    {
        DataFileEntry entry = Assert.Single(RecordingDownloads.Of(
            Manifest,
            [File("Scope baseline/U8_1.crtrec", Sha.ToUpperInvariant()), File("Scope baseline/U9_1.crtrec", Sha), File("Images/top.png", OtherSha)]));

        string stored = DataTreeLayout.StoredFilePath(Sha, "U8_1.crtrec");
        Assert.Equal(stored, entry.File);
        Assert.Equal(Sha, entry.Checksum);
        Assert.Equal("https://example.org/app-data-v4/Data/" + stored, entry.Url);
    }

    // A board file can say anything (Security): no checksum, no download - and with no address to go by, none at all.
    [Fact]
    public void What_is_no_checksum_is_not_fetched_nor_anything_without_an_address()
    {
        Assert.Empty(RecordingDownloads.Of(Manifest, [File("a.crtrec", "../../evil"), File("b.crtrec", "")]));
        Assert.Empty(RecordingDownloads.Of([Manifest[0]], [File("a.crtrec", Sha)]));
        Assert.Empty(RecordingDownloads.Of([], [File("a.crtrec", Sha)]));
    }
}
