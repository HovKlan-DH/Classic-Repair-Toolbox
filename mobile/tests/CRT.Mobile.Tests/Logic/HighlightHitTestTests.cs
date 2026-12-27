using Avalonia;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class HighlightHitTestTests
{
    private static HighlightRow Rect(string label, int x, int y, int width, int height) =>
        new() { BoardLabel = label, X = x, Y = y, Width = width, Height = height };

    [Fact]
    public void Of_two_rectangles_holding_the_tap_the_smaller_wins()
    {
        HighlightRow[] highlights = [HighlightHitTestTests.Rect("U7", 0, 0, 400, 400), HighlightHitTestTests.Rect("R1", 100, 100, 20, 20)];

        Assert.Equal("R1", HighlightHitTest.LabelAt(highlights, new Point(110, 110), reach: 0));
        Assert.Equal("U7", HighlightHitTest.LabelAt(highlights, new Point(300, 300), reach: 0));

        // Whichever the board lists first.
        Assert.Equal("R1", HighlightHitTest.LabelAt(highlights.Reverse(), new Point(110, 110), reach: 0));
    }

    // From the nearest edge to a tap beside it, above or below it, or from the nearest corner to
    // one off a corner - and 0 inside, its edges included.
    [Theory]
    [InlineData(90, 110, 10)]
    [InlineData(150, 110, 10)]
    [InlineData(120, 95, 5)]
    [InlineData(120, 128, 8)]
    [InlineData(97, 96, 5)]
    [InlineData(146, 128, 10)]
    [InlineData(120, 110, 0)]
    [InlineData(140, 120, 0)]
    public void The_distance_to_a_rectangle_is_from_its_nearest_edge_or_corner(double x, double y, double distance)
    {
        Assert.Equal(distance, HighlightHitTest.DistanceTo(new Rect(100, 100, 40, 20), new Point(x, y)), precision: 9);
    }

    [Fact]
    public void A_tap_as_far_as_the_reach_still_takes_the_rectangle()
    {
        HighlightRow[] highlights = [HighlightHitTestTests.Rect("R1", 0, 0, 10, 10)];

        Assert.Equal("R1", HighlightHitTest.LabelAt(highlights, new Point(30, 5), reach: 20));
        Assert.Equal("R1", HighlightHitTest.LabelAt(highlights, new Point(5, -20), reach: 20));
        Assert.Null(HighlightHitTest.LabelAt(highlights, new Point(30.5, 5), reach: 20));
    }

    [Fact]
    public void A_rectangle_holding_the_tap_beats_a_nearer_small_one_beside_it()
    {
        HighlightRow[] highlights = [HighlightHitTestTests.Rect("R1", 0, 0, 10, 10), HighlightHitTestTests.Rect("U7", 12, 0, 400, 400)];

        Assert.Equal("U7", HighlightHitTest.LabelAt(highlights, new Point(13, 5), reach: 50));
    }

    [Fact]
    public void A_tap_beside_every_rectangle_takes_the_nearest_within_reach()
    {
        HighlightRow[] highlights = [HighlightHitTestTests.Rect("R1", 0, 0, 10, 10), HighlightHitTestTests.Rect("R2", 40, 0, 10, 10)];

        Assert.Equal("R2", HighlightHitTest.LabelAt(highlights, new Point(32, 5), reach: 20));
        Assert.Null(HighlightHitTest.LabelAt(highlights, new Point(25, 100), reach: 20));
    }

    [Fact]
    public void A_rectangle_with_a_negative_size_is_the_same_rectangle()
    {
        Assert.Equal(new Rect(70, 80, 30, 20), HighlightHitTest.RectOf(HighlightHitTestTests.Rect("C1", 100, 100, -30, -20)));
    }
}
