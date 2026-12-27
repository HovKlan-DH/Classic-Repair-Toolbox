using System.Text.Json;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Data;

// ###########################################################################################
// THE REAL DATA: every board the desktop CRT ships reads here, and everything this app opens on
// it is listed. Read from the desktop CRT's repository when it sits beside this one
// (../Classic-Repair-Toolbox/Assets/Data, the installers' copy of the live tree); skipped when
// it does not.
// ###########################################################################################
public sealed class ShippedDataTests
{
    private static readonly string? DataFolder = ShippedDataTests.FindDataFolder();

    [Fact]
    public void The_main_file_reads_and_every_board_it_lists_has_a_board_file()
    {
        string folder = ShippedDataTests.RequireData();

        MainFile main = JsonSerializer.Deserialize(File.ReadAllBytes(Path.Combine(folder, DataTree.MainFilePath)), DataJson.Default.MainFile)!;

        Assert.InRange(main.FormatVersion, 1, DataTree.FormatVersion);
        Assert.NotEmpty(main.Boards);

        foreach (BoardListing board in main.Boards)
            Assert.True(File.Exists(Path.Combine(folder, DataTree.BoardFilePath(board.BoardId))), $"No board file for {board.BoardId}.");
    }

    [Fact]
    public void Every_board_reads_and_every_schematic_picture_is_one_of_its_files()
    {
        string folder = ShippedDataTests.RequireData();
        string[] boardFiles = Directory.GetFiles(folder, "board.json", SearchOption.AllDirectories);

        Assert.NotEmpty(boardFiles);

        foreach (string path in boardFiles)
        {
            BoardFile board = JsonSerializer.Deserialize(File.ReadAllBytes(path), DataJson.Default.BoardFile)!;
            var files = board.Files.ToDictionary(f => f.Name, StringComparer.Ordinal);

            Assert.InRange(board.FormatVersion, 1, DataTree.FormatVersion);

            foreach (SchematicRow schematic in board.Schematics)
            {
                Assert.True(files.TryGetValue(schematic.ImageFile, out StoredFileRow? file), $"{path}: [{schematic.ImageFile}] is not listed.");
                Assert.True(
                    File.Exists(Path.Combine([folder, .. DataTree.StoredFilePath(file!.Sha256, file.Name).Split('/')])),
                    $"{path}: the bytes of [{schematic.ImageFile}] are not in the store.");
            }
        }
    }

    // What a component panel opens - pictures, baselines, datasheets, how the baselines were
    // measured - is all on the board's list of files, its bytes in the store; and every
    // component's panel reads in every region the board has.
    [Fact]
    public void Every_file_a_component_panel_opens_is_one_of_the_boards_files()
    {
        string folder = ShippedDataTests.RequireData();
        int components = 0;

        foreach (string path in Directory.GetFiles(folder, "board.json", SearchOption.AllDirectories))
        {
            BoardFile board = JsonSerializer.Deserialize(File.ReadAllBytes(path), DataJson.Default.BoardFile)!;
            var files = board.Files.ToDictionary(f => f.Name, StringComparer.Ordinal);

            IEnumerable<string> opened = board.ComponentImages.Concat(board.ScopeBaselines).Select(image => image.File)
                .Concat(board.ComponentFiles.Select(file => file.File))
                .Concat(board.BoardFiles.Where(file => file.Category.Trim().Equals(ComponentContent.ScopeMeasurements, StringComparison.OrdinalIgnoreCase)).Select(file => file.File))
                .Where(name => name.Trim().Length > 0)
                .Distinct(StringComparer.Ordinal);

            foreach (string name in opened)
            {
                Assert.True(files.TryGetValue(name, out StoredFileRow? file), $"{path}: [{name}] is not listed.");
                Assert.True(
                    File.Exists(Path.Combine([folder, .. DataTree.StoredFilePath(file!.Sha256, file.Name).Split('/')])),
                    $"{path}: the bytes of [{name}] are not in the store.");
            }

            IReadOnlyList<string> regions = ComponentContent.RegionsOf(board) is { Count: > 0 } listed ? listed : [ComponentContent.Pal];

            foreach (string label in board.Components.Select(row => row.BoardLabel).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                foreach (string region in regions)
                {
                    List<ComponentImageRow> images = ComponentContent.ImagesOf(board, label, region);
                    List<PinLine> pins = ComponentContent.PinsOf(board, label, region, images);

                    Assert.All(pins.Where(pin => pin.HasImage), pin => Assert.InRange(pin.FirstImage, 0, images.Count - 1));
                    Assert.NotEmpty(ComponentContent.TitleOf(label, ComponentContent.RowOf(board, label, region)));
                }

                components++;
            }
        }

        Assert.True(components > 1000, $"Only {components} components were read.");
    }

    internal static string RequireData()
    {
        if (ShippedDataTests.DataFolder is null)
            Assert.Skip("The desktop CRT's repository is not beside this one (../Classic-Repair-Toolbox).");

        return ShippedDataTests.DataFolder;
    }

    private static string? FindDataFolder()
    {
        for (DirectoryInfo? folder = new(AppContext.BaseDirectory); folder is not null; folder = folder.Parent)
        {
            if (File.Exists(Path.Combine(folder.FullName, "CRT-Mobile.slnx")))
            {
                string data = Path.Combine(folder.FullName, "..", "Classic-Repair-Toolbox", "Assets", "Data");
                return File.Exists(Path.Combine(data, DataTree.MainFilePath)) ? Path.GetFullPath(data) : null;
            }
        }

        return null;
    }
}
