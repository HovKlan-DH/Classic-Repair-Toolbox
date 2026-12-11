using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A live screen cut off at an end of the oscilloscope's converter, and the volts a division that hold it (ScreenClipping; owner report,
// 2026-12-11, of the 12 V supply pin of a C64 250425's U18 captured at 1 V a division: "it shows as a pure flat line, and that seems
// not right - surely there must be some noise there?" - every one of its 1.4 million points was the converter's top, 8.12 V).
public sealed class ScreenClippingTests
{
    private static readonly OscilloscopeEntry Model = new() { VoltsDivList = "500mV,1V,2V,5V,10V" };

    private static byte[] Codes(Func<int, byte> codeAt) => [.. Enumerable.Range(0, 1400).Select(codeAt)];

    // ---- which ends -----------------------------------------------------------------------------

    [Fact]
    public void A_screen_inside_the_converter_is_cut_off_nowhere()
    {
        Assert.False(ScreenClipping.Of(Codes(at => (byte)(52 + at % 125))).Any);
        Assert.False(ScreenClipping.Of(Codes(_ => 254)).Any);
        Assert.False(ScreenClipping.Of(Codes(_ => 1)).Any);
    }

    // U18's pin 28 as the round read it: every point 255 - "average 8.12 V, peak to peak 0.00 V".
    [Fact]
    public void A_screen_of_the_converters_top_alone_is_cut_off_at_its_top()
    {
        ClippedEnds clipped = ScreenClipping.Of(Codes(_ => 255));

        Assert.Equal((true, false), (clipped.Top, clipped.Bottom));
        Assert.Equal("its top", clipped.Where);
    }

    [Fact]
    public void A_screen_at_the_converters_foot_is_cut_off_there_and_one_at_both_at_both()
    {
        ClippedEnds foot = ScreenClipping.Of(Codes(_ => 0));
        ClippedEnds both = ScreenClipping.Of(Codes(at => (byte)(at % 2 == 0 ? 0 : 255)));

        Assert.Equal((false, true, "its foot"), (foot.Top, foot.Bottom, foot.Where));
        Assert.Equal((true, true, "both its ends"), (both.Top, both.Bottom, both.Where));
    }

    // A spike or two past the converter is no reason to show the whole pin with fewer steps: a hundredth of the points is.
    [Fact]
    public void A_few_points_at_an_end_are_no_cut_and_a_hundredth_of_them_is()
    {
        Assert.False(ScreenClipping.Of(Codes(at => (byte)(at < 13 ? 255 : 150))).Any);
        Assert.True(ScreenClipping.Of(Codes(at => (byte)(at < 14 ? 255 : 150))).Top);
        Assert.True(ScreenClipping.Of(Codes(at => (byte)(at < 14 ? 0 : 150))).Bottom);
    }

    [Fact]
    public void No_points_are_cut_off_nowhere() => Assert.False(ScreenClipping.Of([]).Any);

    // ---- what to set ------------------------------------------------------------------------------

    // The 12 V pin: 1 V a division with 0 V three divisions down goes to 2 V, 0 V still three divisions down - 6 V - and 12 V is then
    // code 202 of 255: on the converter, and on the screen (it ends at 14 V).
    [Fact]
    public void Cut_off_at_its_top_it_gets_the_next_volts_with_0_V_where_it_stood_on_the_screen()
    {
        ScreenVolts? wider = ScreenClipping.Wider(new ClippedEnds(true, false), 1, -3, Model);

        Assert.Equal(new ScreenVolts(2, -6), wider);

        double code = (12 / (wider!.Value.VoltsPerDivision / 25)) + 127 + (wider.Value.ZeroVolts / wider.Value.VoltsPerDivision * 25);
        Assert.InRange(code, 1, 254);
    }

    [Fact]
    public void Cut_off_at_its_top_with_0_V_in_the_middle_0_V_stays_in_the_middle()
    {
        Assert.Equal(new ScreenVolts(2, 0), ScreenClipping.Wider(new ClippedEnds(true, false), 1, 0, Model));
    }

    // What goes under 0 V has half the screen once 0 V is in the middle - at the same volts.
    [Fact]
    public void Cut_off_at_its_foot_with_0_V_under_the_middle_0_V_goes_to_the_middle_at_the_same_volts()
    {
        Assert.Equal(new ScreenVolts(1, 0), ScreenClipping.Wider(new ClippedEnds(false, true), 1, -3, Model));
    }

    [Fact]
    public void Cut_off_at_its_foot_with_0_V_in_the_middle_it_gets_the_next_volts()
    {
        Assert.Equal(new ScreenVolts(2, 0), ScreenClipping.Wider(new ClippedEnds(false, true), 1, 0, Model));
    }

    // A 9 V AC line, 12.7 V either way: more volts, around 0 V.
    [Fact]
    public void Cut_off_at_both_ends_it_gets_the_next_volts_with_0_V_in_the_middle()
    {
        Assert.Equal(new ScreenVolts(2, 0), ScreenClipping.Wider(new ClippedEnds(true, true), 1, -3, Model));
    }

    [Fact]
    public void The_steps_are_the_models_and_the_usual_ones_with_no_model()
    {
        Assert.Equal(new ScreenVolts(5, -15), ScreenClipping.Wider(new ClippedEnds(true, false), 2, -6, Model));
        Assert.Equal(new ScreenVolts(2, -6), ScreenClipping.Wider(new ClippedEnds(true, false), 1, -3, null));

        // Set fine on the oscilloscope, between two steps: the next step up.
        Assert.Equal(2, ScreenClipping.Wider(new ClippedEnds(true, false), 1.5, 0, Model)!.Value.VoltsPerDivision);
    }

    [Fact]
    public void With_no_step_further_up_nothing_cut_off_or_no_scale_there_is_nothing_to_set()
    {
        Assert.Null(ScreenClipping.Wider(new ClippedEnds(true, false), 10, -30, Model));
        Assert.Null(ScreenClipping.Wider(default, 1, -3, Model));
        Assert.Null(ScreenClipping.Wider(new ClippedEnds(true, false), 0, -3, Model));
        Assert.Null(ScreenClipping.Wider(new ClippedEnds(true, false), 1, double.NaN, Model));
    }
}
