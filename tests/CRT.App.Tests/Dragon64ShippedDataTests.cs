using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON 64, ISSUE 5 AND ISSUE 6 (2026-12-24), made from Ciaran Anscomb's KiCad project (Issue 5's version of it Julian Brown's).
// What every Dragon board is held to is DragonShippedDataTests'; here is what the two Dragon 64s wire, and what differs.
// ###########################################################################################
public abstract class Dragon64ShippedDataTests(string boardName, int components)
    : DragonShippedDataTests(new DragonBoard("Dragon 64", boardName, components, 5, 5, 40, "LM1889N", "/", []))
{
    // The buses: A0 of the CPU, the SAM and the ROMs on /A0, D0 (a ROM's O0) on /D0, and so on.
    [Theory]
    [InlineData("IC38", 24)]
    [InlineData("IC39", 16)]
    [InlineData("IC5", 8)]
    [InlineData("IC8", 8)]
    [InlineData("IC11", 8)]
    [InlineData("IC34", 22)]
    [InlineData("IC37", 22)]
    public Task A_chips_address_and_data_pins_are_on_those_very_lines_of_the_real_board(string label, int lines) =>
        this.AssertOnTheBusAsync(label, lines);

    // The clocks and control lines the notes tell somebody to probe first, from the chip that drives each to the CPU.
    [Theory]
    [InlineData("E", "/E")]
    [InlineData("Q", "/Q")]
    [InlineData("/RESET", "/~{RESET}")]
    [InlineData("/HALT", "/~{HALT}")]
    [InlineData("/IRQ", "/~{IRQ}")]
    [InlineData("/FIRQ", "/~{FIRQ}")]
    [InlineData("/NMI", "/~{NMI}")]
    [InlineData("R/W", "/R~{W}")]
    public Task The_CPUs_control_pins_are_on_their_lines(string name, string net) => this.AssertWiredAsync("IC38", name, net);

    // What the notes say of the two PIAs, the ACIA and the ROMs, read off the board: each line named there is on the pin named.
    [Theory]
    [InlineData("IC5", "PA7", "/PIAs/JCMP")]
    [InlineData("IC5", "CB1", "/Video/~{FS}")]
    [InlineData("IC5", "/IRQA", "/~{IRQ}")]
    [InlineData("IC5", "/CS2", "/P0")]
    [InlineData("IC8", "PA0", "/PIAs/TAPE")]
    [InlineData("IC8", "PA2", "/PIAs/DAC0")]
    [InlineData("IC8", "PB0", "/PIAs/~{BUSY}")]
    [InlineData("IC8", "PB1", "/PIAs/SBS")]
    [InlineData("IC8", "PB2", "/ROMSEL")]
    [InlineData("IC8", "PB3", "/PIAs/CSS")]
    [InlineData("IC8", "PB7", "/PIAs/~{A}G")]
    [InlineData("IC8", "CA2", "/PIAs/MOTOR")]
    [InlineData("IC8", "CB1", "/CART")]
    [InlineData("IC8", "/IRQB", "/~{FIRQ}")]
    [InlineData("IC8", "/CS2", "/P1")]
    [InlineData("IC11", "/CS1", "/P0")]
    [InlineData("IC34", "/CE", "/ROM0")]
    [InlineData("IC37", "/CE", "/ROM1")]
    [InlineData("IC39", "VCLK", "/VCLK")]
    public Task The_notes_say_what_the_board_wires(string label, string name, string net) => this.AssertWiredAsync(label, name, net);
}

// ###########################################################################################
// ISSUE 6: Ciaran Anscomb's own, with links and a second fire button.
// ###########################################################################################
public sealed class Dragon64Issue6ShippedDataTests() : Dragon64ShippedDataTests("Issue 6", 244)
{
    // Its line sync reaches PIA 0 through LK4, and the VDG's /MS goes to LK3.
    [Theory]
    [InlineData("IC5", "CA1", "/PIAs/~{PHS}")]
    [InlineData("IC10", "/MS", "/Video/~{MS}")]
    public Task Its_links_stand_between_the_chips(string label, string name, string net) => this.AssertWiredAsync(label, name, net);
}

// ###########################################################################################
// ISSUE 5: a faithful copy of the original, its tracks included (said by its maker, Julian Brown, 2026-12-24), without Issue 6's
// additions.
// ###########################################################################################
public sealed class Dragon64Issue5ShippedDataTests() : Dragon64ShippedDataTests("Issue 5", 237)
{
    // The three links' places are wired through: the line sync, /MS on the field sync, and Z7 straight to its resistor.
    [Theory]
    [InlineData("IC5", "CA1", "~{NHS}")]
    [InlineData("IC39", "/HS", "~{NHS}")]
    [InlineData("IC10", "/MS", "/Video/~{FS}")]
    [InlineData("IC10", "/FS", "/Video/~{FS}")]
    [InlineData("IC39", "Z7", "Net-(IC39-Z7)")]
    public Task What_Issue_6_links_is_wired_through(string label, string name, string net) => this.AssertWiredAsync(label, name, net);

    // *** THE WHOLE DIFFERENCE BETWEEN THE TWO, *** so a change made to one board and forgotten on the other fails here.
    [Fact]
    public void It_is_Issue_6_without_the_second_fire_button_and_three_links()
    {
        Dictionary<string, ComponentEntry> five = this.Content.Board.Components.ToDictionary(row => row.BoardLabel);
        Dictionary<string, ComponentEntry> six = ContentOf(IdOf("Dragon 64", "Issue 6")).Board.Components.ToDictionary(row => row.BoardLabel);

        Assert.Empty(five.Keys.Except(six.Keys));
        Assert.Equal(["C68", "C69", "L3", "L4", "LK1", "LK3", "LK4"], six.Keys.Except(five.Keys).Order(StringComparer.Ordinal));

        static string Said(ComponentEntry row) =>
            string.Join("|", row.FriendlyName, row.TechnicalNameOrValue, row.Category, row.Package, row.Purpose);

        Assert.Equal(
            ["IC10", "PL3", "PL5", "R72"],
            five.Keys.Where(label => Said(five[label]) != Said(six[label])).Order(StringComparer.Ordinal));
        Assert.Equal("22KΩ", five["R72"].TechnicalNameOrValue);
        Assert.Equal("5-pin DIN", five["PL3"].TechnicalNameOrValue);
    }

    // Issue 6 is a replica with changes, and its images say so; Issue 5 follows the original.
    [Fact]
    public void It_is_called_a_replica_nowhere()
    {
        Assert.Equal(["Top", "Bottom"], this.Content.Board.Schematics.Take(2).Select(picture => picture.SchematicName));
        Assert.DoesNotContain("replica", DataTreeJson.Write(BoardDocumentMapping.ToDocument(this.Content, name => name, [])), StringComparison.OrdinalIgnoreCase);
    }

    // A note naming a part this board does not have would send somebody looking for it.
    [Fact]
    public void No_note_names_a_part_only_Issue_6_has()
    {
        string[] gone = ["C68", "C69", "L3", "L4", "LK1", "LK3", "LK4"];

        Assert.All(this.Content.Board.Components, row =>
            Assert.DoesNotContain(gone, label => System.Text.RegularExpressions.Regex.IsMatch(row.Purpose, $@"\b{label}\b")));
    }
}
