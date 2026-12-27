using System.Globalization;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The colors of CRT's oscilloscope screen (ScopeScreenColors): everything on it can be read, and the replay on a collection's page - the same
// screen, drawn by a script of its own - is in the very same ones.
public sealed class ScopeScreenColorsTests
{
    private static string Text(uint color) => "#" + (color & 0xFFFFFF).ToString("x6", CultureInfo.InvariantCulture);

    public static TheoryData<uint, uint, double> Pairs => new()
    {
        // Words: 4.5 to 1.
        { ScopeScreenColors.AxisText, ScopeScreenColors.Background, 4.5 },
        { ScopeScreenColors.AxisText, ScopeScreenColors.Control, 4.5 },
        { ScopeScreenColors.AxisText, ScopeScreenColors.ControlPointed, 4.5 },
        { ScopeScreenColors.AxisText, ScopeScreenColors.CursorBox, 4.5 },
        { ScopeScreenColors.Trigger, ScopeScreenColors.Background, 4.5 },
        { ScopeScreenColors.Trigger, ScopeScreenColors.Control, 4.5 },
        { ScopeScreenColors.Trigger, ScopeScreenColors.ControlPointed, 4.5 },
        { ScopeScreenColors.Channel1, ScopeScreenColors.Background, 4.5 },
        { ScopeScreenColors.Channel1, ScopeScreenColors.Control, 4.5 },
        { ScopeScreenColors.Channel1, ScopeScreenColors.ControlPointed, 4.5 },
        { ScopeScreenColors.CursorText, ScopeScreenColors.Control, 4.5 },
        { ScopeScreenColors.CursorText, ScopeScreenColors.ControlPointed, 4.5 },
        { ScopeScreenColors.CursorText, ScopeScreenColors.CursorBox, 4.5 },

        // The crosshair's tags and the 0 V marker are written on their own color.
        { ScopeScreenColors.Background, ScopeScreenColors.Cursor, 4.5 },
        { ScopeScreenColors.Background, ScopeScreenColors.Channel1, 4.5 },
        { ScopeScreenColors.Background, ScopeScreenColors.Selection, 4.5 },

        // Marks: 3 to 1 - but the grid's lines, one at every division, discreet on purpose (owner request, 2026-12-04: "darker solid lines
        // instead of the lighter dots"): 2 to 1, the frame and the axes with their marks of the fifths standing out from them.
        { ScopeScreenColors.Grid, ScopeScreenColors.Background, 2 },
        { ScopeScreenColors.Axis, ScopeScreenColors.Background, 3 },
        { ScopeScreenColors.Cursor, ScopeScreenColors.Background, 3 },
        { ScopeScreenColors.Selection, ScopeScreenColors.Background, 3 },
        { ScopeScreenColors.Selection, ScopeScreenColors.Control, 3 },
    };

    [Theory]
    [MemberData(nameof(Pairs))]
    public void Everything_on_the_screen_can_be_read(uint color, uint ground, double least)
    {
        double ratio = RegionColors.ContrastRatio(Text(color), Text(ground));

        Assert.True(ratio >= least, $"{Text(color)} on {Text(ground)} is {ratio:F2} to 1");
    }

    // The grid's lines quieter than the frame and the axes they stand between.
    [Fact]
    public void The_grid_is_quieter_than_the_axes() =>
        Assert.True(
            RegionColors.ContrastRatio(Text(ScopeScreenColors.Grid), Text(ScopeScreenColors.Background))
            < RegionColors.ContrastRatio(Text(ScopeScreenColors.Axis), Text(ScopeScreenColors.Background)));

    // A color changed on one side alone fails here.
    [Theory]
    [InlineData("BACKGROUND", ScopeScreenColors.Background)]
    [InlineData("GRID", ScopeScreenColors.Grid)]
    [InlineData("AXIS", ScopeScreenColors.Axis)]
    [InlineData("AXIS_TEXT", ScopeScreenColors.AxisText)]
    [InlineData("TRACE", ScopeScreenColors.Channel1)]
    [InlineData("TRIGGER", ScopeScreenColors.Trigger)]
    [InlineData("CURSOR", ScopeScreenColors.Cursor)]
    [InlineData("CURSOR_BOX_EDGE", ScopeScreenColors.CursorBoxEdge)]
    [InlineData("SELECTION", ScopeScreenColors.Selection)]
    public void The_replay_on_a_collections_page_is_in_the_same_colors(string name, uint color) =>
        Assert.Contains($" {name} = \"{Text(color)}\"", Script(), StringComparison.Ordinal);

    // The trigger level's dashed line too, and a selection's band.
    [Fact]
    public void The_replays_level_line_is_the_same()
    {
        Assert.Contains(
            string.Create(CultureInfo.InvariantCulture, $"LEVEL_LINE_SHARE = {ScopeScreenColors.LevelLineShare}, LEVEL_LINE_DASH = {ScopeScreenColors.LevelLineDash};"),
            Script(), StringComparison.Ordinal);
        Assert.Contains(
            string.Create(CultureInfo.InvariantCulture, $"SELECTION_SHARE = {ScopeScreenColors.SelectionShare}, SELECTION_SHADE = {ScopeScreenColors.SelectionShadeShare};"),
            Script(), StringComparison.Ordinal);
    }

    // And its controls are CRT's, in CRT's order (owner request, 2026-12-04: "T/DIV V/DIV Trigger level Tigger type 0V position").
    [Fact]
    public void The_replays_controls_are_crts_in_its_order()
    {
        string[] keys = ["time", "volts", "level", "kind", "zero"];
        string list = "[" + string.Join(", ", keys.Zip(VirtualScopeWording.ControlNames, (key, name) => $"[\"{key}\", \"{name}\"]")) + "]";

        Assert.Equal(keys.Length, VirtualScopeWording.ControlNames.Length);
        Assert.Contains(list, Script(), StringComparison.Ordinal);
    }

    // And it says the trigger type in CRT's words (owner request, 2026-12-04: "how can we also show the text for it").
    [Fact]
    public void The_replays_trigger_types_are_crts_words()
    {
        Assert.Contains(
            "KIND_WORDS = [" + string.Join(", ", VirtualScopeWording.TriggerTypes.Select(word => $"\"{word}\"")) + "];",
            Script(), StringComparison.Ordinal);
        Assert.Contains("this.kindWord.textContent = KIND_WORDS[kind]", Script(), StringComparison.Ordinal);
    }

    // And its 0 V position moves as CRT's does (owner request, 2026-12-04: "intervals of 0.5V instead of 1V") - a step changed on one side
    // alone fails here.
    [Fact]
    public void The_replays_zero_position_steps_as_crts()
    {
        Assert.Contains(
            string.Create(CultureInfo.InvariantCulture, $"ZERO_STEP = {ZeroPosition.StepVolts}, ZERO_MOST_DIVISIONS = {ZeroPosition.MostDivisions};"),
            Script(), StringComparison.Ordinal);
        Assert.Contains("Math.min(ZERO_STEP, view.volts)", Script(), StringComparison.Ordinal);
    }

    // And its 0 V marker is CRT's flag saying "0V", the volt labels' size (owner request, 2026-12-09: "Should be same for web replay and
    // everywhere else this is used") - a size or a word changed on one side alone fails here.
    [Fact]
    public void The_replays_zero_flag_is_crts()
    {
        Assert.Contains(
            string.Create(
                CultureInfo.InvariantCulture,
                $"var ZERO_FLAG_BACK = {VirtualScopeGeometry.ZeroFlagBack}, ZERO_FLAG_POINT = {VirtualScopeGeometry.ZeroFlagPoint}, ZERO_FLAG_HALF = {VirtualScopeGeometry.ZeroFlagHalf}, ZERO_FLAG_CLEAR = {VirtualScopeGeometry.ZeroFlagClear}, ZERO_FLAG_TEXT = \"{VirtualScopeWording.ZeroFlag}\";"),
            Script(), StringComparison.Ordinal);
        Assert.Contains("zeroFlag(flagY, grid.x, text, zeroOff)", Script(), StringComparison.Ordinal);
    }

    // And its trigger level steps as CRT's does (owner request, 2026-12-08: "adjustable to 0.1V... so, 0.1V, 0.2V, 0.3V etc.") - a step
    // changed on one side alone fails here, and so does a step written as a number again.
    [Fact]
    public void The_replays_trigger_level_steps_as_crts()
    {
        Assert.Contains(
            string.Create(CultureInfo.InvariantCulture, $"var LEVEL_STEP = {ScopeFormatting.TriggerLevelStepVolts};"),
            Script(), StringComparison.Ordinal);
        Assert.Contains("var at = view.level / LEVEL_STEP,", Script(), StringComparison.Ordinal);
    }

    private static string Script()
    {
        string? folder = AppContext.BaseDirectory;

        while (folder is not null && !File.Exists(Path.Combine(folder, "Classic-Repair-Toolbox.slnx")))
        {
            folder = Path.GetDirectoryName(folder);
        }

        Assert.NotNull(folder);
        return File.ReadAllText(Path.Combine(folder, "server", "src", "CRT.Server", "Handlers", "Collections", "CollectionReplay.js"));
    }
}
