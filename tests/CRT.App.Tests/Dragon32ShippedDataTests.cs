using System.Text.RegularExpressions;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON 32, MARK 2 (2026-12-25), made from Stewart Orchard's schematic, captured from a real board, and Julian Brown's PCB layout
// of it. One sheet, 16 RAM chips in two banks, two 8K ROMs - and two resistors soldered on by their wires, which no PCB has.
// ###########################################################################################
public sealed class Dragon32Mark2ShippedDataTests()
    : DragonShippedDataTests(new DragonBoard("Dragon 32", "Mark 2", 222, 0, 1, 43, "LM1889", "", ["Rflying1", "Rflying2"]))
{
    [Theory]
    [InlineData("IC19", 24)]
    [InlineData("IC15", 16)]
    [InlineData("IC26", 8)]
    [InlineData("IC35", 8)]
    [InlineData("IC17", 21)]
    [InlineData("IC18", 21)]
    public Task A_chips_address_and_data_pins_are_on_those_very_lines_of_the_real_board(string label, int lines) =>
        this.AssertOnTheBusAsync(label, lines);

    // The lines the notes tell somebody to probe, and what they say of the PIAs, the ROMs and the SAM.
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
    [InlineData("IC26", "PA7", "COMPARATOR")]
    [InlineData("IC26", "CA1", "~{NHS}")]
    [InlineData("IC26", "CB1", "~{FS}")]
    [InlineData("IC26", "/IRQA", "~{IRQ}")]
    [InlineData("IC26", "/CS2", "~{P0}")]
    [InlineData("IC35", "PA0", "CASIN")]
    [InlineData("IC35", "PA2", "DAC0")]
    [InlineData("IC35", "PB0", "BUSY")]
    [InlineData("IC35", "PB1", "BITSND")]
    [InlineData("IC35", "PB3", "CSS")]
    [InlineData("IC35", "CA2", "MOTOR")]
    [InlineData("IC35", "CB1", "~{CART}")]
    [InlineData("IC35", "/IRQB", "~{FIRQ}")]
    [InlineData("IC35", "/CS2", "~{P1}")]
    [InlineData("IC18", "/CS", "~{R0}")]
    [InlineData("IC17", "/CS", "~{R1}")]
    public Task The_notes_say_what_the_board_wires(string label, string name, string net) => this.AssertWiredAsync(label, name, net);

    // *** EACH RAM CHIP'S NOTE NAMES ITS BIT AND ITS BANK, *** which is what somebody with a failing memory test goes by.
    [Fact]
    public async Task Every_RAM_chips_note_says_the_bit_and_the_bank_the_board_wires()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        List<ComponentEntry> ram = [.. this.Content.Board.Components.Where(row => row.TechnicalNameOrValue == "4116")];

        Assert.Equal(16, ram.Count);

        var seen = new HashSet<string>();

        foreach (ComponentEntry chip in ram)
        {
            string bit = NetOf(root, chip.BoardLabel, "2");
            string bank = NetOf(root, chip.BoardLabel, "4") == "~{RAS0}" ? "lower" : "upper";

            Assert.Equal("M" + bit, NetOf(root, chip.BoardLabel, "14"));
            Assert.StartsWith($"RAM bit {bit[1..]} of the {bank} 16K", chip.Purpose);
            Assert.True(seen.Add(bank + bit), $"{chip.BoardLabel} is a second {bank} {bit}");
        }
    }

    // A diode's pin 1 is its cathode, as in KiCad's own footprints. Which way round each one is was read off the scan of a bare board; these
    // are the ones the wiring alone gives away, and D11, which stood the other way round until the project was corrected.
    [Theory]
    [InlineData("D1", "1", "+12V")]
    [InlineData("D6", "1", "+5V")]
    [InlineData("D9", "1", "+5V")]
    [InlineData("R15", "1", "+5V")]
    [InlineData("D11", "1", "~{RES}")]
    [InlineData("D11", "2", "~{HALT}")]
    public async Task A_diode_stands_the_way_round_the_real_board_has_it(string label, string pin, string net)
    {
        KiCadProjectRoot root = await this.ProjectAsync();

        Assert.Equal(net, NetOf(root, label, pin));
    }

    [Fact]
    public void Every_diode_names_its_anode_and_cathode()
    {
        List<ComponentEntry> diodes = [.. this.Content.Board.Components.Where(row => row.Category == "Diode")];

        // Eleven by their labels, and R15 - a 1N914 in a place numbered as a resistor.
        Assert.Equal(12, diodes.Count);
        Assert.All(diodes, diode => Assert.Equal(
            ["1 K", "2 A"],
            this.Content.Board.ComponentPins.Where(pin => pin.BoardLabel == diode.BoardLabel).Select(pin => $"{pin.Pin} {pin.Name}")));
    }

    // The relay's coil is switched by TR1 and its contacts go to the cassette socket - and the PCB has all four, two of them on two pads.
    [Fact]
    public async Task The_relays_coil_and_contacts_are_where_its_pins_say()
    {
        KiCadProjectRoot root = await this.ProjectAsync();

        Assert.Equal(
            ["1 Coil", "2 Coil", "3 Contact", "4 Contact"],
            this.Content.Board.ComponentPins.Where(pin => pin.BoardLabel == "RLA1").Select(pin => $"{pin.Pin} {pin.Name}"));
        Assert.Equal("+12V", NetOf(root, "RLA1", "1"));
        Assert.Equal(NetOf(root, "TR1", "2"), NetOf(root, "RLA1", "2"));
        Assert.Equal(NetOf(root, "PL4", "1"), NetOf(root, "RLA1", "3"));
        Assert.Equal(NetOf(root, "PL4", "3"), NetOf(root, "RLA1", "4"));
    }

    // Crossed out on the schematic: somebody looking for a missing part must not take one of these for it.
    [Fact]
    public void The_twelve_places_left_empty_are_said_to_be()
    {
        Assert.Equal(
            ["C51", "C55", "C59", "C60", "C61", "C64", "C65", "C66", "C68", "R66", "R72", "R74"],
            this.Content.Board.Components.Where(row => row.Purpose.StartsWith("Not fitted", StringComparison.Ordinal))
                .Select(row => row.BoardLabel).Order(StringComparer.Ordinal));
    }

    // The PCB file is the project's own but for two scans of a bare board laid under it, some 18 of its 24 MB, which are not published.
    [Fact]
    public void The_PCB_file_carries_no_scans()
    {
        BoardDocument.StoredFileRow pcb = Assert.Single(this.Document.Files, file => file.Name.EndsWith(".kicad_pcb", StringComparison.Ordinal));

        Assert.DoesNotMatch(new Regex(@"^\t\(image", RegexOptions.Multiline), File.ReadAllText(StoredPath(pcb)));
        Assert.True(pcb.Size < 6_000_000, $"{pcb.Size} bytes");
    }

    // A note naming a part this board does not have would send somebody looking for it.
    [Fact]
    public void Every_part_a_note_names_is_on_the_board()
    {
        HashSet<string> labels = [.. this.Content.Board.Components.Select(row => row.BoardLabel)];

        Assert.All(this.Content.Board.Components, row => Assert.All(
            Regex.Matches(row.Purpose, @"\b(?:IC|TR|PL|XL|RV|RLA|[CDLR])\d+\b").Select(match => match.Value).Where(label => label is not ("D0" or "R0" or "R1" or "R2")),
            label => Assert.Contains(label, labels)));
    }
}
