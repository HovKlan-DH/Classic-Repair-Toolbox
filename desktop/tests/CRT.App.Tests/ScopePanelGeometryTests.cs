using Avalonia;
using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// Where the controls and readings stand inside the scope's screen (ScopePanelGeometry; owner requests, 2026-12-03).
public sealed class ScopePanelGeometryTests
{
    // "Trigger type" the wider control, as the screen lays them out.
    private static ScopePanelLayout Of(double width, double height, int controls = 5, int readings = 6) =>
        ScopePanelGeometry.Of(new Size(width, height), VirtualScopeGeometry.MarkingsUnit(width), controls, readings, widerControl: controls > 3 ? 3 : -1);

    // The controls over the graph, the readings under it - so it has all the width.
    [Theory]
    [InlineData(1200, 500)]
    [InlineData(1200, 280)]
    [InlineData(420, 300)]
    public void The_controls_stand_over_the_graph_and_the_readings_under_it(double width, double height)
    {
        ScopePanelLayout layout = Of(width, height);

        Assert.Equal((0.0, 0.0), (layout.Room.Left, layout.Room.Right));
        Assert.All(layout.Controls, rect => Assert.InRange(rect.Bottom, 0, layout.Room.Top));
        Assert.All(layout.Readings, rect => Assert.InRange(rect.Top, height - layout.Room.Bottom, height));
        Assert.All(layout.Controls, rect => Assert.Equal(layout.Controls[0].Y, rect.Y));
        Assert.All(layout.Readings, rect => Assert.Equal(layout.Readings[0].Y, rect.Y));
    }

    // Wide enough, each name stands beside its value and every one is as wide as the others.
    [Fact]
    public void A_wide_screen_has_each_name_beside_its_value()
    {
        Assert.False(Of(1200, 500).IsTwoLines);

        // And wider still, each one has room for the longest.
        ScopePanelLayout layout = Of(1500, 500);
        Assert.False(layout.IsTwoLines);
        Assert.All(layout.Readings, rect => Assert.Equal(layout.Readings[0].Width, rect.Width, 9));
    }

    // Narrower: over it, and higher for that - "985.257 kHz" with more room than "-880mV".
    [Fact]
    public void A_narrow_screen_has_each_name_over_its_value()
    {
        ScopePanelLayout layout = Of(600, 560);

        Assert.True(layout.IsTwoLines);
        Assert.True(layout.Readings[^1].Width > layout.Readings[0].Width);
        Assert.True(layout.Controls[0].Height > Of(850, 560).Controls[0].Height);
    }

    // The capture window's screen, some 400 wide, keeps room for "1.28090 MHz" over "Frequency" - the last of them - beside five other
    // readings, "Duty" the sixth since 2026-12-04, which left it cut off.
    [Fact]
    public void A_narrow_screen_keeps_room_for_the_frequency()
    {
        ScopePanelLayout layout = Of(400, 300);

        Assert.True(layout.IsTwoLines);
        Assert.True(layout.Readings[^1].Width >= 88, $"{layout.Readings[^1].Width}");
    }

    // Whatever the screen: inside it, none over another, and as many as asked for.
    [Theory]
    [InlineData(600, 340)]
    [InlineData(760, 340)]
    [InlineData(900, 420)]
    [InlineData(1200, 280)]
    [InlineData(1920, 1000)]
    [InlineData(400, 400)]
    public void They_stand_inside_the_screen_and_over_none_of_each_other(double width, double height)
    {
        ScopePanelLayout layout = Of(width, height);
        List<Rect> all = [.. layout.Controls, .. layout.Readings];

        Assert.Equal((5, 6), (layout.Controls.Count, layout.Readings.Count));
        Assert.All(all, rect => Assert.True(new Rect(0, 0, width, height).Inflate(1e-6).Contains(rect), $"{rect} of {width} x {height}"));

        for (int i = 0; i < all.Count; i++)
        {
            Assert.All(all.Skip(i + 1), other => Assert.False(all[i].Deflate(0.5).Intersects(other), $"{all[i]} over {other}"));
        }

        // The graph's own room is outside all of them.
        var graph = new Rect(0, layout.Room.Top, width, height - layout.Room.Top - layout.Room.Bottom);
        Assert.All(all, rect => Assert.False(graph.Deflate(1e-6).Intersects(rect)));
    }

    // The readings alone - a recording with nothing to turn - and nothing at all.
    [Fact]
    public void With_nothing_to_show_the_graph_has_it_all()
    {
        Assert.Equal(new Thickness(0), Of(1200, 500, 0, 0).Room);
        Assert.Equal(new Thickness(0), ScopePanelGeometry.Of(default, 1, 4, 6).Room);

        ScopePanelLayout readings = Of(1200, 500, 0, 6);
        Assert.Empty(readings.Controls);
        Assert.Equal(0, readings.Room.Top);
        Assert.Equal(6, readings.Readings.Count);

        ScopePanelLayout controls = Of(1200, 500, 4, 0);
        Assert.Equal(0, controls.Room.Bottom);
        Assert.Equal(4, controls.Controls.Count);
    }

    // "Trigger type"'s three kinds (owner request, 2026-12-04): side by side inside its cell, right of its name - or under it, in a narrow
    // screen where every name stands over its value - none overlapping another.
    [Theory]
    [InlineData(1200)]
    [InlineData(520)]
    public void The_trigger_kinds_stand_side_by_side_inside_their_cell(double width)
    {
        ScopePanelLayout layout = Of(width, 400);
        Rect cell = layout.Controls[3];
        double unit = VirtualScopeGeometry.MarkingsUnit(width);
        IReadOnlyList<Rect> kinds = ScopePanelGeometry.KindsIn(cell, layout.IsTwoLines, unit);

        Assert.Equal(3, kinds.Count);
        Assert.All(kinds, kind => Assert.True(cell.Contains(kind), $"{kind} is outside {cell}"));
        Assert.All(kinds, kind => Assert.True(kind.Width > 8 && kind.Height > 8, $"{kind} is too small"));
        Assert.True(kinds[0].Right <= kinds[1].Left + 1e-9 && kinds[1].Right <= kinds[2].Left + 1e-9);

        // Beside the name, three fifths of the cell at most; under it, in its lower half.
        Assert.True(layout.IsTwoLines ? kinds[0].Top >= cell.Center.Y - 1e-9 : kinds[0].Left >= cell.Left + cell.Width * 0.4 - 1e-9);
    }

    // "Trigger type" holds the word for the kind picked too (owner request, 2026-12-04: "how can we also show the text for it"): wider than the
    // other controls, which are as wide as each other - a fifth on one line, half again where the names stand over their values.
    [Theory]
    [InlineData(1200, false)]
    [InlineData(850, false)]
    [InlineData(400, true)]
    public void The_trigger_type_is_wider_than_the_other_controls(double width, bool twoLines)
    {
        ScopePanelLayout layout = Of(width, 400);

        Assert.Equal(twoLines, layout.IsTwoLines);
        Assert.Equal((twoLines ? 1.5 : 1.2) * layout.Controls[0].Width, layout.Controls[3].Width, 9);
        Assert.All(layout.Controls.Where((_, i) => i != 3), rect => Assert.Equal(layout.Controls[0].Width, rect.Width, 9));
    }

    // ###########################################################################################
    // "... so it is always visible" (owner request, 2026-12-04): the word for the kind picked stands whole inside the cell - beside the name
    // and left of the kinds, or on the name's line over them - over neither, a little smaller where it must be, never less than three quarters.
    // Sizes about as drawn: the name "Trigger type" at 10 points some 55 wide, the longest word, "Falling", bold at 13 some 47.
    // ###########################################################################################
    [Theory]
    [InlineData(1920)]
    [InlineData(1200)]
    [InlineData(850)]
    [InlineData(600)]
    [InlineData(400)]
    public void The_word_for_the_trigger_type_stands_whole_beside_its_name(double width)
    {
        ScopePanelLayout layout = Of(width, 400);
        Rect cell = layout.Controls[3];
        double unit = VirtualScopeGeometry.MarkingsUnit(width);
        IReadOnlyList<Rect> kinds = ScopePanelGeometry.KindsIn(cell, layout.IsTwoLines, unit);

        TriggerTypeTexts texts = ScopePanelGeometry.TextsIn(cell, layout.IsTwoLines, unit, 55 * unit, 13 * unit, 47 * unit, 17 * unit);

        Assert.InRange(texts.Scale, 0.75, 1);
        Assert.Equal(47 * unit * texts.Scale, texts.Word.Width, 9);
        Assert.Equal(55 * unit * texts.Scale, texts.Name.Width, 9);
        Assert.True(cell.Contains(texts.Word) && cell.Contains(texts.Name), $"{texts} is outside {cell}");
        Assert.True(texts.Name.Right < texts.Word.Left, $"{texts.Name} runs into {texts.Word}");
        Assert.All(kinds, kind => Assert.False(kind.Intersects(texts.Word) || kind.Intersects(texts.Name), $"{kind} is under {texts}"));

        // Beside each other on one line - its middle the cell's, or the upper half's over the kinds.
        double middle = layout.IsTwoLines ? cell.Y + cell.Height / 4 : cell.Center.Y;
        Assert.Equal(middle, texts.Word.Center.Y, 9);
        Assert.Equal(middle, texts.Name.Center.Y, 9);
    }

    // With no room even three quarters as large, the name is cut short rather than the word.
    [Fact]
    public void With_no_room_the_name_gives_way_to_the_word()
    {
        var cell = new Rect(0, 0, 70, 38);
        TriggerTypeTexts texts = ScopePanelGeometry.TextsIn(cell, true, 1, 55, 13, 47, 17);

        Assert.Equal(0.75, texts.Scale);
        Assert.Equal(47 * 0.75, texts.Word.Width, 9);
        Assert.True(texts.Name.Width < 55 * 0.75);
        Assert.True(texts.Name.Right < texts.Word.Left);
        Assert.True(cell.Contains(texts.Word));
    }
}
