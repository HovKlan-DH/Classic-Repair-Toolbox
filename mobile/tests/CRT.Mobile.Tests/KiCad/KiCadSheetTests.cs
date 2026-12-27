using Avalonia;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// What a schematic sheet tells of its nets beyond the fixture's: every kind of label, polylines,
// and power symbols of several units or body styles, or borrowing another symbol's drawing.
public sealed class KiCadSheetTests
{
    // The bounds a saved calibration maps onto the sheet's picture: wires, polylines and labels.
    [Fact]
    public void Every_kind_of_label_and_the_polylines_are_read_and_the_bounds_hold_them()
    {
        KiCadSheet sheet = KiCadSheetTests.Read("""
            (wire (pts (xy 10 10) (xy 20 10)))
            (polyline (pts (xy 30 40) (xy 90 80)))
            (label "L" (at 15 10 0))
            (label (at 12 10 0))
            (global_label "G" (shape input) (at 5 70 0))
            (hierarchical_label "H" (shape input) (at 70 5 0))
            """);

        Assert.Equal(["L", "", "G", "H"], sheet.Labels.Select(l => l.Text));
        Assert.Equal([new Point(30, 40), new Point(90, 80)], Assert.Single(sheet.Polylines));
        Assert.Equal(new Rect(5, 5, 85, 75), sheet.WorldBounds);
    }

    // A power symbol of two units and two body styles, each part with its own power pin: the
    // placed symbol's unit and body style ("convert" in older files, "body_style" first when a
    // file gives both) pick the pin, and so the
    // net's name. Its Value, "~", names nothing.
    [Theory]
    [InlineData("", "A")]
    [InlineData("(unit 2)", "B")]
    [InlineData("(body_style 2)", "C")]
    [InlineData("(convert 2)", "C")]
    [InlineData("(body_style 1) (convert 2)", "A")]
    [InlineData("(unit 2) (body_style 2)", null)]
    public void A_power_symbols_unit_and_body_style_pick_its_pin(string placed, string? net)
    {
        KiCadSheet sheet = KiCadSheetTests.Read($"""
            (lib_symbols
              (symbol "lib:PWR" (power)
                (symbol "PWR_1_1" (pin power_in line (at 0 0 0) (length 0) (name "A") (number "1")))
                (symbol "PWR_2_1" (pin power_in line (at 0 0 0) (length 0) (name "B") (number "1")))
                (symbol "PWR_1_2" (pin power_in line (at 0 0 0) (length 0) (name "C") (number "1")))))
            (symbol (lib_id "lib:PWR") (at 10 10 0) {placed} (property "Value" "~"))
            """);

        Assert.Equal(net is null ? [] : [net], sheet.PowerLabels.Select(l => l.Text));
    }

    // "lib:PWR2" extends "PWR": with nothing of its own it is drawn as PWR, power pin and all;
    // with any drawing of its own - even a rectangle or arc with one point - it keeps its own,
    // which has no pin. Text draws nothing, nor a polyline without points.
    [Theory]
    [InlineData("", true)]
    [InlineData("(text \"x\" (at 0 0 0))", true)]
    [InlineData("(polyline (pts))", true)]
    [InlineData("(rectangle (start 0 0) (end 1 1))", false)]
    [InlineData("(rectangle (start 0 0))", false)]
    [InlineData("(rectangle (end 1 1))", false)]
    [InlineData("(polyline (pts (xy 0 0) (xy 1 1)))", false)]
    [InlineData("(bezier (pts (xy 0 0) (xy 1 1)))", false)]
    [InlineData("(circle (center 0 0) (radius 1))", false)]
    [InlineData("(arc (start 0 0))", false)]
    [InlineData("(arc (mid 0 0))", false)]
    [InlineData("(arc (end 0 0))", false)]
    public void A_symbol_extending_another_is_drawn_as_it_unless_it_draws_something_itself(string drawing, bool borrows)
    {
        KiCadSheet sheet = KiCadSheetTests.Read($"""
            (lib_symbols
              (symbol "lib:PWR" (power)
                (symbol "PWR_1_1" (pin power_in line (at 0 0 0) (length 0) (name "P") (number "1"))))
              (symbol "lib:PWR2" (extends "PWR")
                (symbol "PWR2_1_1" {drawing})))
            (symbol (lib_id "lib:PWR2") (at 10 10 0) (property "Value" "~"))
            """);

        Assert.Equal(borrows ? ["P"] : [], sheet.PowerLabels.Select(l => l.Text));
    }

    private static KiCadSheet Read(string body) =>
        KiCadSheet.Read(KiCadFixtures.Root($"""
            (kicad_sch (version 20230121) (generator eeschema)
            {body}
            )
            """), "sheet.kicad_sch", null);
}
