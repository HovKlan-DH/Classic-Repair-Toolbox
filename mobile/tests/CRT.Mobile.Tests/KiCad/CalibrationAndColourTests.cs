using Avalonia;
using Avalonia.Media;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.KiCad;

public sealed class CalibrationAndColourTests
{
    private static readonly Rect World = new(10, 20, 100, 50);
    private static readonly Size Image = new(1000, 500);

    // ---- Calibration ----

    [Fact]
    public void Without_a_row_the_world_is_stretched_over_the_whole_picture()
    {
        Calibration calibration = Calibration.For(new BoardFile(), "Top");

        Assert.Equal(Calibration.Identity, calibration);
        Assert.Equal(new Point(0, 0), calibration.ToImage(new Point(10, 20), CalibrationAndColourTests.World, CalibrationAndColourTests.Image));
        Assert.Equal(new Point(1000, 500), calibration.ToImage(new Point(110, 70), CalibrationAndColourTests.World, CalibrationAndColourTests.Image));
    }

    // The desktop CRT's WorldToImagePixel: the share of the bounds, turned round when mirrored,
    // scaled by a share of the picture and moved by the offset.
    [Fact]
    public void A_row_mirrors_scales_and_moves_and_a_tap_maps_back()
    {
        var calibration = new Calibration(OffsetX: 30, OffsetY: -10, ScaleX: 0.9, ScaleY: 1.1, MirrorX: true, MirrorY: false);
        var world = new Point(35, 30);

        Point pixel = calibration.ToImage(world, CalibrationAndColourTests.World, CalibrationAndColourTests.Image);
        Point back = calibration.ToWorld(pixel, CalibrationAndColourTests.World, CalibrationAndColourTests.Image);

        Assert.Equal(30 + ((1 - 0.25) * 0.9 * 1000), pixel.X, precision: 9);
        Assert.Equal(-10 + (0.2 * 1.1 * 500), pixel.Y, precision: 9);
        Assert.Equal(world.X, back.X, precision: 9);
        Assert.Equal(world.Y, back.Y, precision: 9);
    }

    // Mirrored down: a point a fifth of the way down the bounds lands four fifths of the way down
    // the picture, and a tap there maps back to it.
    [Fact]
    public void A_row_mirrored_down_turns_the_view_upside_down_and_a_tap_maps_back()
    {
        var calibration = new Calibration(OffsetX: 0, OffsetY: 0, ScaleX: 1, ScaleY: 1, MirrorX: false, MirrorY: true);

        Point pixel = calibration.ToImage(new Point(35, 30), CalibrationAndColourTests.World, CalibrationAndColourTests.Image);
        Point back = calibration.ToWorld(pixel, CalibrationAndColourTests.World, CalibrationAndColourTests.Image);

        Assert.Equal(250, pixel.X, precision: 9);
        Assert.Equal(400, pixel.Y, precision: 9);
        Assert.Equal(35, back.X, precision: 9);
        Assert.Equal(30, back.Y, precision: 9);
    }

    // A view with no width or no height, or a row scaling the picture to nothing either way,
    // maps no point.
    [Fact]
    public void A_view_or_a_row_of_no_size_maps_no_point()
    {
        Assert.Equal(default(Point), Calibration.Identity.ToImage(new Point(35, 30), new Rect(10, 20, 0, 50), CalibrationAndColourTests.Image));
        Assert.Equal(default(Point), Calibration.Identity.ToImage(new Point(35, 30), new Rect(10, 20, 100, 0), CalibrationAndColourTests.Image));
        Assert.Equal(default(Point), new Calibration(0, 0, 0, 1, false, false).ToWorld(new Point(250, 100), CalibrationAndColourTests.World, CalibrationAndColourTests.Image));
        Assert.Equal(default(Point), new Calibration(0, 0, 1, 0, false, false).ToWorld(new Point(250, 100), CalibrationAndColourTests.World, CalibrationAndColourTests.Image));
    }

    // 10 px a mm across, 10 px a mm down: a 0.5 mm track is 5 px wide; at scale 2 across, 7.5,
    // and at scale 2 down the same.
    [Fact]
    public void A_length_is_the_mean_of_the_two_axes_scales()
    {
        Assert.Equal(5, Calibration.Identity.LengthOnImage(0.5, CalibrationAndColourTests.World, CalibrationAndColourTests.Image), precision: 9);
        Assert.Equal(7.5, new Calibration(0, 0, -2, 1, false, false).LengthOnImage(0.5, CalibrationAndColourTests.World, CalibrationAndColourTests.Image), precision: 9);
        Assert.Equal(7.5, new Calibration(0, 0, 1, -2, false, false).LengthOnImage(0.5, CalibrationAndColourTests.World, CalibrationAndColourTests.Image), precision: 9);
    }

    [Theory]
    [InlineData("Bottom", 1)]
    [InlineData(" bottom ", 2)]
    [InlineData("Top", 0)]
    public void A_pictures_row_is_found_by_its_exact_name_first_then_by_its_name_trimmed_in_any_case(string name, double offset)
    {
        var board = new BoardFile();
        board.KiCadCalibrations.Add(new KiCadCalibrationRow { Schematic = "BOTTOM ", OffsetX = 2 });
        board.KiCadCalibrations.Add(new KiCadCalibrationRow { Schematic = "Bottom", OffsetX = 1 });

        Assert.Equal(offset, Calibration.For(board, name).OffsetX);
    }

    // ---- Colours ----

    [Fact]
    public void Blank_colours_are_DeepSkyBlue_on_a_board_Orange_on_a_sheet_and_DodgerBlue_on_the_other_side()
    {
        TraceColours board = TraceColours.Of(new SchematicRow(), isSheet: false);
        TraceColours sheet = TraceColours.Of(new SchematicRow(), isSheet: true);

        Assert.Equal(new TraceColours(Colors.DeepSkyBlue, 0.45, Colors.DodgerBlue, 0.45), board);
        Assert.Equal(Colors.Orange, sheet.ThisSide);
    }

    [Fact]
    public void A_pictures_highlight_colours_its_traces_unless_its_own_trace_colours_are_given()
    {
        var highlighted = new SchematicRow { HighlightColor = "Red", HighlightOpacity = "0.9" };
        var own = new SchematicRow
        {
            HighlightColor = "Red",
            TraceHighlightColor = "#00FF00",
            TraceHighlightOpacity = "0.3",
            OppositeTraceHighlightColor = "Purple",
            OppositeTraceHighlightOpacity = "0.6",
        };

        Assert.Equal(new TraceColours(Colors.Red, 1.0, Colors.DodgerBlue, 1.0), TraceColours.Of(highlighted, isSheet: false));
        Assert.Equal(new TraceColours(Color.Parse("#00FF00"), 0.3, Colors.Purple, 0.6), TraceColours.Of(own, isSheet: true));
    }

    [Theory]
    [InlineData(0.45, 0.2925)]
    [InlineData(1.0, 0.38)]
    [InlineData(0.12, 0.10)]
    [InlineData(0.05, 0.05)]
    public void A_pour_is_filled_lighter_than_its_tracks(double copper, double fill) =>
        Assert.Equal(fill, TraceColours.ZoneFill(copper), precision: 9);
}
