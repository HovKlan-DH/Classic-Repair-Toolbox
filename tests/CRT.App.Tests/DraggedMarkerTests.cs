using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// Where a marker dragged on the live screen is drawn (DraggedMarker; owner request, 2026-12-02).
public sealed class DraggedMarkerTests
{
    private static TimeSpan At(double seconds) => TimeSpan.FromSeconds(seconds);

    // Dragged it stands where it is dragged to, whatever the oscilloscope still says; let go of, until it says so too.
    [Fact]
    public void It_stands_where_it_is_dragged_until_the_oscilloscope_says_so()
    {
        var marker = new DraggedMarker();
        Assert.Equal(0.75, marker.Shown(0.75, At(0)));

        marker.DragTo(1.25, within: 0.125);
        Assert.True(marker.IsDragged);
        Assert.Equal(1.25, marker.Shown(0.75, At(5)));

        marker.LetGo(At(5));
        Assert.Equal(1.25, marker.Shown(0.75, At(5.5)));
        Assert.Equal(1.24, marker.Shown(1.24, At(6)));

        // Turned on the oscilloscope itself after that, it follows.
        Assert.Equal(2, marker.Shown(2, At(6.1)));
    }

    // Refused by the oscilloscope: back where it says after a moment.
    [Fact]
    public void A_value_the_oscilloscope_does_not_take_is_let_go_of()
    {
        var marker = new DraggedMarker();
        marker.DragTo(99, within: 0.125);
        marker.LetGo(At(1));

        Assert.Equal(99, marker.Shown(0.75, At(3)));
        Assert.Equal(0.75, marker.Shown(0.75, At(3.1)));
    }

    [Fact]
    public void Letting_go_of_one_not_dragged_is_nothing()
    {
        var marker = new DraggedMarker();
        marker.LetGo(At(1));

        Assert.False(marker.IsDragged);
        Assert.Null(marker.Shown(null, At(2)));
    }
}
