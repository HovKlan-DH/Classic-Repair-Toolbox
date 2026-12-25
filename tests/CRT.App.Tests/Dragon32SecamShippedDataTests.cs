using System.Text.RegularExpressions;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON 32, ISSUE 2A SECAM (2026-12-25) - one computer on TWO boards that work only with each other, each a board of its own in CRT
// and made from a KiCad project of its own by Julian Brown.
//
// The main board makes SECAM of discrete parts, so it has no LM1889; the power board makes RGB with three transistor arrays, which have
// neither a ground nor a supply pin.
// ###########################################################################################
public sealed class Dragon32SecamMainShippedDataTests()
    : DragonShippedDataTests(new DragonBoard("Dragon 32", Board, 206, 0, 9, 34, "", "/CPU/", [], SupplyPins: 66))
{
    internal const string Board = "Issue 2A SECAM main board";

    [Theory]
    [InlineData("IC19", 24)]
    [InlineData("IC15", 16)]
    [InlineData("IC26", 8)]
    [InlineData("IC35", 8)]
    [InlineData("IC17", 21)]
    [InlineData("IC18", 21)]
    public Task A_chips_address_and_data_pins_are_on_those_very_lines_of_the_real_board(string label, int lines) =>
        this.AssertOnTheBusAsync(label, lines);

    // The lines the notes tell somebody to probe, and what they say of the PIAs, the ROMs and the video.
    [Theory]
    [InlineData("IC19", "E", "E")]
    [InlineData("IC19", "Q", "Q")]
    [InlineData("IC19", "/RESET", "~{RES}")]
    [InlineData("IC19", "/HALT", "~{HALT}")]
    [InlineData("IC19", "/IRQ", "~{IRQ}")]
    [InlineData("IC19", "/FIRQ", "~{FIRQ}")]
    [InlineData("IC19", "/NMI", "~{NMI}")]
    [InlineData("IC15", "VCLK", "VCLK")]
    [InlineData("IC15", "/HS", "~{NHS}")]
    [InlineData("IC12", "/MS", "~{FS}")]
    [InlineData("IC12", "/FS", "~{FS}")]
    [InlineData("IC26", "PA7", "PA7")]
    [InlineData("IC26", "CA1", "~{NHS}")]
    [InlineData("IC26", "CB1", "~{FS}")]
    [InlineData("IC26", "/IRQA", "~{IRQ}")]
    [InlineData("IC26", "/IRQB", "~{IRQ}")]
    [InlineData("IC35", "CA2", "MOTOR")]
    [InlineData("IC35", "/IRQA", "~{FIRQ}")]
    [InlineData("IC35", "/IRQB", "~{FIRQ}")]
    [InlineData("IC18", "/CS", "~{E18}")]
    [InlineData("IC17", "/CS", "~{E17}")]
    public Task The_notes_say_what_the_board_wires(string label, string name, string net) => this.AssertWiredAsync(label, name, net);

    // *** EACH RAM CHIP'S NOTE NAMES ITS BIT, *** which is what somebody with a failing memory test goes by.
    [Fact]
    public async Task Every_RAM_chips_note_says_the_bit_the_board_wires()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        List<ComponentEntry> ram = [.. this.Content.Board.Components.Where(row => row.TechnicalNameOrValue == "M3732H")];

        Assert.Equal(8, ram.Count);

        foreach (ComponentEntry chip in ram)
        {
            string bit = NetOf(root, chip.BoardLabel, "2")[^1..];

            Assert.Equal("/CPU/D" + bit, NetOf(root, chip.BoardLabel, "2"));
            Assert.Equal("DO" + bit, NetOf(root, chip.BoardLabel, "14"));
            Assert.StartsWith($"RAM bit {bit}:", chip.Purpose);
        }

        Assert.Equal(8, ram.Select(chip => chip.Purpose).Distinct().Count());
    }

    // Numbered as resistors on the boards as they left the factory: somebody measuring one must not take its few ohms for a short.
    [Fact]
    public void The_five_inductors_numbered_as_resistors_are_said_to_be_inductors()
    {
        List<ComponentEntry> coils = [.. this.Content.Board.Components.Where(row => row.BoardLabel[0] == 'R' && row.TechnicalNameOrValue.EndsWith("uH", StringComparison.Ordinal))];

        Assert.Equal(["R76", "R77", "R89", "R95", "R98"], coils.Select(row => row.BoardLabel).Order(StringComparer.Ordinal));
        Assert.All(coils, row => Assert.Equal(("Misc", "Coil inductor"), (row.Category, row.FriendlyName)));
        Assert.All(coils, row => Assert.StartsWith("An inductor", row.Purpose));
    }

    [Fact]
    public void Every_part_a_note_names_is_on_the_board() => Dragon32SecamPowerShippedDataTests.AssertNotesNameParts(this.Content.Board, "PL10");
}

public sealed class Dragon32SecamPowerShippedDataTests()
    : DragonShippedDataTests(new DragonBoard("Dragon 32", Board, 94, 4, 3, 3, "", "", [], SupplyPins: 0))
{
    private const string Board = "Issue 2A SECAM power board";

    // *** THE TWO BOARDS MEET AT ONE PLUG, *** and CRT names its nine pins alike on both. The nets are of two projects that know nothing of
    // each other, so this is also what says the two belong together.
    [Theory]
    [InlineData("1", "+12V", "+12V", "+12V")]
    [InlineData("2", "+5V", "+5V", "+5V")]
    [InlineData("3", "-5V", "-5V", "-5V")]
    [InlineData("4", "GND", "GND", "GND")]
    [InlineData("5", "SOUND", "SOUND", "SOUND")]
    [InlineData("6", "COMPOSITE", "Composite", "SECAM_COMP")]
    [InlineData("7", "LUMA", "LUMA'2", "LUMA")]
    [InlineData("8", "PHIA", "phiA", "phiA")]
    [InlineData("9", "PHIB", "phiB", "phiB")]
    public async Task The_plug_to_the_main_board_is_the_main_boards_pin_for_pin(string pin, string name, string onMain, string onPower)
    {
        using var main = new Dragon32SecamMainShippedDataTests();

        Assert.Equal(name, Assert.Single(this.Content.Board.ComponentPins, row => row.BoardLabel == "PL10" && row.Pin == pin).Name);
        Assert.Equal(name, Assert.Single(main.Content.Board.ComponentPins, row => row.BoardLabel == "PL6" && row.Pin == pin).Name);
        Assert.Equal(onPower, NetOf(await this.ProjectAsync(), "PL10", pin));
        Assert.Equal(onMain, NetOf(await main.ProjectAsync(), "PL6", pin));
    }

    // The three regulators have three pin orders, and a probe on the wrong leg says the wrong thing of them.
    [Theory]
    [InlineData("REG1", "VO", "+5V")]
    [InlineData("REG1", "GND", "GND")]
    [InlineData("REG2", "VO", "-5V")]
    [InlineData("REG2", "GND", "GND")]
    [InlineData("REG3", "VO", "+12V")]
    [InlineData("REG3", "GND", "GND")]
    [InlineData("PL11", "Sound", "pl11_3b")]
    public Task A_regulators_and_a_plugs_pins_are_where_the_notes_say(string label, string name, string net) =>
        this.AssertWiredAsync(label, name, net);

    // The composite video of the main board reaches the TV modulator through R39.
    [Fact]
    public async Task The_modulator_gets_the_main_boards_composite_video()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        string[] ends = [NetOf(root, "R39", "1"), NetOf(root, "R39", "2")];

        Assert.Contains("SECAM_COMP", ends);
        Assert.Contains(NetOf(root, "UM1", "1"), ends);
    }

    [Fact]
    public void Every_part_a_note_names_is_on_the_board() => AssertNotesNameParts(this.Content.Board, "PL6");

    // A note naming a part this board does not have would send somebody looking for it; `other` is the plug of the other board.
    internal static void AssertNotesNameParts(BoardData board, string other)
    {
        HashSet<string> labels = [.. board.Components.Select(row => row.BoardLabel), other, "D0", "R2"];

        Assert.All(board.Components, row => Assert.All(
            Regex.Matches(row.Purpose, @"\b(?:IC|TR|PL|XL|VR|RL|LK|DL|UM|TP|SW|REG|[CDLRT])\d+\b").Select(match => match.Value),
            label => Assert.Contains(label, labels)));
    }
}
