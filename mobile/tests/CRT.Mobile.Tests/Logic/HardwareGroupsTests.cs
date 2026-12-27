using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class HardwareGroupsTests
{
    private static BoardListing Row(string hardware, string board) => new() { HardwareName = hardware, BoardName = board, BoardId = board };

    [Fact]
    public void Each_hardware_is_listed_once_where_the_main_file_first_names_it_with_its_boards_in_order()
    {
        IReadOnlyList<HardwareGroup> groups = HardwareGroups.From(
        [
            HardwareGroupsTests.Row("Commodore 64", "250407"),
            HardwareGroupsTests.Row("Commodore VIC-20", "324003"),
            HardwareGroupsTests.Row("Commodore 64", "250469"),
        ]);

        Assert.Equal(["Commodore 64", "Commodore VIC-20"], groups.Select(g => g.Name));
        Assert.Equal(["250407", "250469"], groups[0].Boards.Select(b => b.BoardName));
    }

    [Fact]
    public void A_row_without_a_hardware_name_belongs_to_the_row_above()
    {
        IReadOnlyList<HardwareGroup> groups = HardwareGroups.From(
        [
            HardwareGroupsTests.Row("Commodore 64", "250407"),
            HardwareGroupsTests.Row("  ", "250469"),
        ]);

        HardwareGroup only = Assert.Single(groups);
        Assert.Equal(2, only.Boards.Count);
    }

    [Fact]
    public void Hardware_names_are_trimmed()
    {
        IReadOnlyList<HardwareGroup> groups = HardwareGroups.From(
        [
            HardwareGroupsTests.Row("Commodore 64 ", "250407"),
            HardwareGroupsTests.Row(" Commodore 64", "250469"),
        ]);

        Assert.Equal("Commodore 64", Assert.Single(groups).Name);
    }
}
