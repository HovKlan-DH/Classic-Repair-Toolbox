using Avalonia;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// Which wires of a sheet a label names, and the names a child sheet's nets take from its parent:
// wires join where their ends meet (within 0.02 mm), a label names a run within 0.35 mm, and on
// the parent a child's pin reaches along wires whose ends come within 0.35 mm across and down.
public sealed class SheetNetsTests
{
    // A child sheet with two nets of its own: PIN and PIN2.
    private const string Child = """
        (hierarchical_label "PIN" (shape input) (at 30 30 0))
        (wire (pts (xy 30 30) (xy 40 30)))
        (hierarchical_label "PIN2" (shape input) (at 30 50 0))
        (wire (pts (xy 30 50) (xy 40 50)))
        """;

    // ---- One sheet ----

    // The first two wires meet (0.004 mm apart), the third starts 1 mm on. A label right at
    // 0.35 mm off a wire names its run; at 0.36 mm nothing.
    [Fact]
    public void A_label_names_the_run_of_wires_whose_ends_meet_within_its_reach()
    {
        KiCadSheet sheet = SheetNetsTests.Sheet("""
            (wire (pts (xy 0 0) (xy 10 0)))
            (wire (pts (xy 10.004 0) (xy 20 0)))
            (wire (pts (xy 21 0) (xy 30 0)))
            (label "A" (at 5 0.35 0))
            (label "B" (at 25 0.36 0))
            """, "sheet.kicad_sch");

        Dictionary<string, List<IReadOnlyList<Point>>> byNet = SheetNets.Index([sheet])[0];

        Assert.Equal([new Point(0, 0), new Point(10.004, 0)], byNet["A"].Select(wire => wire[0]));
        Assert.False(byNet.ContainsKey("B"));
    }

    // Two wires ending 10 mm apart straight down the sheet - one above the other - are two runs.
    [Fact]
    public void Wires_ending_apart_straight_down_the_sheet_are_two_runs()
    {
        KiCadSheet sheet = SheetNetsTests.Sheet("""
            (wire (pts (xy 0 10) (xy 5 10)))
            (wire (pts (xy 5 20) (xy 10 20)))
            (label "D" (at 2 10 0))
            """, "sheet.kicad_sch");

        Assert.Equal(new Point(0, 10), Assert.Single(SheetNets.Index([sheet])[0]["D"])[0]);
    }

    // ---- A parent's names on its child ----

    // The pin's wire, a second drawn the other way round, and a third: the label on the third
    // names the pin's net on the child too.
    [Fact]
    public void A_childs_pin_reaches_along_every_wire_of_its_run_to_a_label_on_the_last()
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            """(pin "PIN" input (at 100 105 180))""",
            """
            (wire (pts (xy 100 105) (xy 90 105)))
            (wire (pts (xy 80 105) (xy 90 105)))
            (wire (pts (xy 80 105) (xy 70 105)))
            (label "NET" (at 72 105 0))
            """);

        Assert.Same(index[1]["PIN"], index[1]["NET"]);
    }

    // The pin's end and the wire's end in neighbouring squares of the sheet's grid, 0.02 mm apart,
    // or exactly 0.35 mm apart - across and down.
    [Theory]
    [InlineData(0.69, 0, 0.71, 0)]
    [InlineData(0, 0.69, 0, 0.71)]
    [InlineData(0, 0, 0.35, 0)]
    [InlineData(0, 0, 0, 0.35)]
    public void A_wire_ending_within_reach_of_a_pin_across_or_down_is_on_its_run(double pinX, double pinY, double wireX, double wireY)
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            FormattableString.Invariant($"""(pin "PIN" input (at {pinX} {pinY} 0))"""),
            FormattableString.Invariant($"""
                (wire (pts (xy {wireX} {wireY}) (xy {wireX + 5} {wireY + 5})))
                (label "NET" (at {wireX + 5} {wireY + 5} 0))
                """));

        Assert.Same(index[1]["PIN"], index[1]["NET"]);
    }

    // A wire ending 0.5 mm below the pin - within its square of the grid, beyond its reach - is no
    // part of its run.
    [Fact]
    public void A_wire_ending_beyond_reach_below_a_pin_is_not_on_its_run()
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            """(pin "PIN" input (at 0 0 0))""",
            """
            (wire (pts (xy 0 0) (xy 5 0)))
            (label "B" (at 5 0 0))
            (wire (pts (xy 0 0.5) (xy 0 3)))
            (label "C" (at 0 3 0))
            """);

        Assert.Same(index[1]["PIN"], index[1]["B"]);
        Assert.False(index[1].ContainsKey("C"));
    }

    // A wire of no length is reached within 0.35 mm across and down - a square, so a label
    // 0.25 mm off on both reaches it (0.35 mm away as the crow flies), and one 0.35 mm off on both;
    // one 0.25 mm across but 2 mm down does not.
    [Fact]
    public void A_wire_of_no_length_is_reached_within_a_square_round_it()
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            """
            (pin "PIN" input (at 1 1 0))
            (pin "PIN2" input (at 0 0 0))
            """,
            """
            (wire (pts (xy 1 1) (xy 1 1)))
            (label "Z" (at 1.25 1.25 0))
            (wire (pts (xy 0 0) (xy 0 0)))
            (label "Y" (at 0.35 0.35 0))
            (label "X" (at 1.25 3 0))
            """);

        Assert.Same(index[1]["PIN"], index[1]["Z"]);
        Assert.Same(index[1]["PIN2"], index[1]["Y"]);
        Assert.False(index[1].ContainsKey("X"));
    }

    // The child draws a NET of its own: the parent's name for PIN does not take it over.
    [Fact]
    public void An_alias_never_replaces_a_name_the_child_draws_itself()
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            """(pin "PIN" input (at 100 105 180))""",
            """
            (wire (pts (xy 100 105) (xy 90 105)))
            (label "NET" (at 95 105 0))
            """,
            child: SheetNetsTests.Child + """
                (label "NET" (at 60 60 0))
                (wire (pts (xy 60 60) (xy 70 60)))
                """);

        Assert.NotSame(index[1]["PIN"], index[1]["NET"]);
        Assert.Equal(new Point(60, 60), Assert.Single(index[1]["NET"])[0]);
    }

    // The child has no wire named PIN: the parent's name for it has nothing to name there.
    [Fact]
    public void An_alias_of_a_net_the_child_does_not_draw_names_nothing()
    {
        List<Dictionary<string, List<IReadOnlyList<Point>>>> index = SheetNetsTests.Index(
            """(pin "PIN" input (at 100 105 180))""",
            """
            (wire (pts (xy 100 105) (xy 90 105)))
            (label "NET" (at 95 105 0))
            """,
            child: """
                (hierarchical_label "OTHER" (shape input) (at 30 30 0))
                (wire (pts (xy 30 30) (xy 40 30)))
                """);

        Assert.False(index[1].ContainsKey("NET"));
    }

    // The parent - its pins on a sheet symbol for child.kicad_sch - and the child.
    private static List<Dictionary<string, List<IReadOnlyList<Point>>>> Index(string pins, string body, string child = SheetNetsTests.Child)
    {
        KiCadSheet parent = SheetNetsTests.Sheet($"""
            (sheet (at 200 200) (size 20 20)
              (property "Sheetname" "Child")
              (property "Sheetfile" "child.kicad_sch")
              {pins})
            {body}
            """, "main.kicad_sch");

        return SheetNets.Index([parent, SheetNetsTests.Sheet(child, "child.kicad_sch")]);
    }

    private static KiCadSheet Sheet(string body, string file) =>
        KiCadSheet.Read(KiCadFixtures.Root($"""
            (kicad_sch (version 20230121) (generator eeschema)
            {body}
            )
            """), file, null);
}
