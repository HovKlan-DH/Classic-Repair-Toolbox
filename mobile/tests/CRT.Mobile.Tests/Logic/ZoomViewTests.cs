using Avalonia;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class ZoomViewTests
{
    // A 6000 x 3000 schematic on a 400 x 800 phone screen, held upright.
    private static ZoomView Upright()
    {
        var view = new ZoomView();
        view.SetViewport(new Size(400, 800));
        view.SetImage(new Size(6000, 3000));
        return view;
    }

    [Fact]
    public void A_new_picture_is_shown_whole_and_centred()
    {
        ZoomView view = ZoomViewTests.Upright();

        Assert.Equal(400.0 / 6000, view.Scale, precision: 9);
        Assert.Equal(new Vector(0, 300), view.Offset);
    }

    // Zoomed far enough to cover the screen both ways - a picture still shorter than the screen
    // is centred instead (the next test).
    [Fact]
    public void A_pinch_keeps_the_point_between_the_fingers_where_it_is()
    {
        ZoomView view = ZoomViewTests.Upright();
        var fingers = new Point(150, 380);
        Point before = view.ToImage(fingers);

        view.ZoomAt(fingers, 5);

        Point after = view.ToImage(fingers);
        Assert.Equal(before.X, after.X, precision: 6);
        Assert.Equal(before.Y, after.Y, precision: 6);
    }

    [Fact]
    public void A_picture_still_shorter_than_the_screen_stays_centred_while_zooming()
    {
        ZoomView view = ZoomViewTests.Upright();

        view.ZoomAt(new Point(150, 380), 3);

        Assert.Equal((800 - (3000 * view.Scale)) / 2, view.Offset.Y, precision: 6);
    }

    [Fact]
    public void The_zoom_stops_at_the_whole_picture_and_at_the_closest_zoom()
    {
        ZoomView view = ZoomViewTests.Upright();

        view.ZoomAt(new Point(200, 400), 0.1);
        Assert.True(view.IsFitted);

        view.ZoomAt(new Point(200, 400), 1000);
        Assert.Equal(ZoomView.MostZoom, view.Scale);
    }

    // *** A SMALL PICTURE ZOOMED IN FAR LESS THAN ON THE DESKTOP (owner report, 2026-12-18). *** The
    // CPC 664's "PCB Top", 1600 x 595, stopped at 6.4 times the whole picture on an iPhone 13 mini
    // and at 2.3 on a 13" iPad, where the desktop CRT goes to 20.
    [Theory]
    [InlineData(375, 600)]
    [InlineData(1032, 1200)]
    public void A_picture_of_few_pixels_zooms_in_as_far_as_on_the_desktop(double width, double height)
    {
        var view = new ZoomView();
        view.SetViewport(new Size(width, height));
        view.SetImage(new Size(1600, 595));
        double whole = view.Scale;

        view.ZoomAt(new Point(width / 2, height / 2), 1000);

        Assert.Equal(20 * whole, view.Scale, precision: 9);
    }

    // The furthest in goes by the screen's size, but a smaller one - the component's panel opened,
    // the phone turned - does not zoom a picture out; a pinch then goes on from where it is, out
    // and no further in.
    [Fact]
    public void A_smaller_viewport_keeps_the_closest_zoom_and_a_pinch_goes_on_from_it()
    {
        var view = new ZoomView();
        view.SetViewport(new Size(1032, 1200));
        view.SetImage(new Size(3392, 2979));
        view.ZoomAt(new Point(516, 600), 1000);
        double closest = view.Scale;

        view.SetViewport(new Size(1032, 500));
        Assert.True(view.MaxScale < closest, "The panel leaves less room, and so a lower limit.");
        Assert.Equal(closest, view.Scale, precision: 9);

        view.ZoomAt(new Point(516, 250), 1.1);
        Assert.Equal(closest, view.Scale, precision: 9);

        view.ZoomAt(new Point(516, 250), 0.9);
        Assert.Equal(closest * 0.9, view.Scale, precision: 9);
    }

    [Fact]
    public void Dragging_never_leaves_a_gap_at_an_edge_the_picture_covers()
    {
        ZoomView view = ZoomViewTests.Upright();
        view.ZoomAt(new Point(200, 400), 10);

        view.PanBy(new Vector(1e6, 1e6));
        Assert.Equal(new Vector(0, 0), view.Offset);

        view.PanBy(new Vector(-1e7, -1e7));
        Assert.Equal(400 - (6000 * view.Scale), view.Offset.X, precision: 6);
        Assert.Equal(800 - (3000 * view.Scale), view.Offset.Y, precision: 6);
    }

    [Fact]
    public void Turning_the_phone_keeps_a_whole_picture_whole()
    {
        ZoomView view = ZoomViewTests.Upright();

        view.SetViewport(new Size(800, 400));

        Assert.True(view.IsFitted);
        Assert.Equal(800.0 / 6000, view.Scale, precision: 9);
    }

    [Fact]
    public void Turning_the_phone_keeps_the_zoom_and_what_was_in_the_middle()
    {
        ZoomView view = ZoomViewTests.Upright();
        view.ZoomAt(new Point(200, 400), 5);
        double scale = view.Scale;
        Point middle = view.ToImage(new Point(200, 400));

        view.SetViewport(new Size(800, 400));

        Assert.Equal(scale, view.Scale, precision: 9);
        Point after = view.ToImage(new Point(400, 200));
        Assert.Equal(middle.X, after.X, precision: 6);
        Assert.Equal(middle.Y, after.Y, precision: 6);
    }

    // Turned while zoomed in at the picture's right edge, what was in the middle would leave a gap
    // at the wider screen's right: the picture goes to that edge instead.
    [Fact]
    public void Turning_the_phone_at_the_pictures_edge_leaves_no_gap_there()
    {
        ZoomView view = ZoomViewTests.Upright();
        view.ZoomAt(new Point(200, 400), 5);
        view.PanTo(new Vector(-100000, view.Offset.Y));
        Assert.Equal(400 - (6000 * view.Scale), view.Offset.X, precision: 6);

        view.SetViewport(new Size(800, 400));

        Assert.Equal(800 - (6000 * view.Scale), view.Offset.X, precision: 6);
    }

    // A chosen component brought to the middle, at the zoom it is at (owner request, 2026-12-11) -
    // or as near as the picture's edges let it come.
    [Fact]
    public void Centring_a_point_keeps_the_zoom_and_stops_at_the_pictures_edges()
    {
        ZoomView view = ZoomViewTests.Upright();
        view.ZoomAt(new Point(200, 400), 6);
        double scale = view.Scale;

        view.PanTo(view.OffsetCentring(new Point(3000, 1500)));
        Assert.Equal(scale, view.Scale);
        Assert.Equal(new Point(3000, 1500), view.ToImage(new Point(200, 400)));

        // Where a glide aims: already at the edge, so it slows into a place it stays.
        Assert.Equal(new Vector(0, 0), view.OffsetCentring(new Point(100, 100)));
    }

    // *** SIDEWAYS, A FIFTH OF THE WIDTH WAS BLANK (owner report, 2026-12-13). *** The 250407
    // board's Top (replica), 5000 x 2757, on an iPhone 17 Pro Max turned sideways (956 x 440):
    // fitted whole it was 798 wide; filling the width, the middle of its height is in view.
    [Fact]
    public void Sideways_a_wide_picture_fills_the_width_the_middle_of_its_height_in_view()
    {
        ZoomView view = ZoomViewTests.Sideways(new Size(5000, 2757));
        Assert.Equal(440.0 / 2757, view.Scale, precision: 9);

        view.FillsWidth = true;

        Assert.Equal(956.0 / 5000, view.Scale, precision: 9);
        Assert.True(view.IsFitted);
        Assert.Equal(0, view.Offset.X, precision: 6);
        Assert.Equal((440 - (2757 * view.Scale)) / 2, view.Offset.Y, precision: 6);
    }

    // Pinched out, it is still shown whole; a double tap's way back out fills the width again.
    [Fact]
    public void Sideways_a_picture_filling_the_width_still_zooms_out_to_the_whole()
    {
        ZoomView view = ZoomViewTests.Sideways(new Size(5000, 2757));
        view.FillsWidth = true;

        view.ZoomAt(new Point(478, 220), 0.5);
        Assert.Equal(440.0 / 2757, view.Scale, precision: 9);
        Assert.True(view.IsFitted);

        view.Fit();
        Assert.Equal(956.0 / 5000, view.Scale, precision: 9);
    }

    // Pinched out to the whole, it stays whole when the viewport changes - the status bar coming
    // back after the turn - and does not jump back to filling the width; filling it, it fills it.
    [Fact]
    public void Sideways_a_picture_pinched_out_to_the_whole_stays_whole_in_a_new_viewport()
    {
        ZoomView whole = ZoomViewTests.Sideways(new Size(5000, 2757));
        whole.FillsWidth = true;
        whole.ZoomAt(new Point(478, 220), 0.5);

        whole.SetViewport(new Size(956, 400));

        double scale = 400.0 / 2757;
        Assert.Equal(scale, whole.Scale, precision: 9);
        Assert.Equal((956 - (5000 * scale)) / 2, whole.Offset.X, precision: 6);
        Assert.Equal(0, whole.Offset.Y, precision: 6);

        ZoomView filling = ZoomViewTests.Sideways(new Size(5000, 2757));
        filling.FillsWidth = true;

        filling.SetViewport(new Size(956, 400));

        Assert.Equal(956.0 / 5000, filling.Scale, precision: 9);
    }

    // Filling the width and moved up to its top rows, it stays at its top rows when the viewport
    // changes - the status row over the picture come or gone - rather than going back to the
    // middle of its height; pinched part of the way out, it keeps that zoom.
    [Fact]
    public void Sideways_a_new_viewport_keeps_what_is_in_the_middle_of_the_screen()
    {
        ZoomView top = ZoomViewTests.Sideways(new Size(5000, 2757));
        top.FillsWidth = true;
        top.PanBy(new Vector(0, 1000));
        Assert.Equal(0, top.Offset.Y, precision: 6);

        top.SetViewport(new Size(956, 400));

        Assert.Equal(956.0 / 5000, top.Scale, precision: 9);
        Assert.Equal(-20, top.Offset.Y, precision: 6);

        ZoomView between = ZoomViewTests.Sideways(new Size(5000, 2757));
        between.FillsWidth = true;
        between.ZoomAt(new Point(478, 220), 0.9);
        double scale = between.Scale;
        Assert.InRange(scale, (440.0 / 2757) * 1.01, (956.0 / 5000) * 0.99);

        between.SetViewport(new Size(956, 400));

        Assert.Equal(scale, between.Scale, precision: 9);
    }

    // A picture filling the width would leave less than two thirds of its height in view: whole.
    [Fact]
    public void Sideways_a_tall_picture_is_still_shown_whole()
    {
        ZoomView view = ZoomViewTests.Sideways(new Size(3000, 2400));

        view.FillsWidth = true;

        Assert.Equal(440.0 / 2400, view.Scale, precision: 9);
    }

    // Exactly two thirds of its height in view is enough: 300 x 100 across 900 is 300 high, 200 seen.
    [Fact]
    public void Sideways_a_picture_with_two_thirds_of_its_height_in_view_fills_the_width()
    {
        var view = new ZoomView();
        view.SetViewport(new Size(900, 200));
        view.SetImage(new Size(300, 100));

        view.FillsWidth = true;

        Assert.Equal(3, view.Scale, precision: 9);
    }

    // Upright again, a fitted picture is whole again; one zoomed in keeps its zoom.
    [Fact]
    public void Upright_again_a_fitted_picture_is_whole_and_a_zoomed_one_keeps_its_zoom()
    {
        ZoomView fitted = ZoomViewTests.Sideways(new Size(5000, 2757));
        fitted.FillsWidth = true;

        fitted.FillsWidth = false;
        fitted.SetViewport(new Size(440, 956));

        Assert.Equal(440.0 / 5000, fitted.Scale, precision: 9);

        ZoomView zoomed = ZoomViewTests.Sideways(new Size(5000, 2757));
        zoomed.FillsWidth = true;
        zoomed.ZoomAt(new Point(478, 220), 3);
        double scale = zoomed.Scale;

        zoomed.FillsWidth = false;

        Assert.Equal(scale, zoomed.Scale, precision: 9);
    }

    private static ZoomView Sideways(Size picture)
    {
        var view = new ZoomView();
        view.SetViewport(new Size(956, 440));
        view.SetImage(picture);
        return view;
    }
}
