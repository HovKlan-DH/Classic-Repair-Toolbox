using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// TopLineGeometry - the "Contribute" tab's buttons beside its top line, or under it on a narrow tab (2026-11-25: on
// CRT's narrowest window they left the words some 120 wide, a dozen lines that pushed the workspace below the window),
// and the component info window's beside its title, or under it (owner report, 2026-12-10: on a Mac the popup's title
// stood one letter a line). The windows themselves are ComponentInfoWindowCaptureButtonsTests' and BesideOrUnderTests'.
// ###########################################################################################
public sealed class TopLineGeometryTests
{
    private const double Least = TopLineGeometry.LeastTextWidth;

    // A wide tab: the words keep far more than a line's room beside the buttons.
    [Fact]
    public void On_a_wide_row_the_buttons_stay_beside_the_words()
    {
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth: 1100, buttonsWidth: 430, gap: 16, leastTextWidth: Least));
    }

    // CRT's narrowest window: some 560 wide, the buttons 430 - the words would have 114.
    [Fact]
    public void On_the_narrowest_window_the_buttons_go_under_the_words()
    {
        Assert.True(TopLineGeometry.ButtonsGoUnder(rowWidth: 560, buttonsWidth: 430, gap: 16, leastTextWidth: Least));
    }

    // The words keep exactly their least: still beside; a pixel less: under.
    [Fact]
    public void The_least_text_width_itself_keeps_the_buttons_beside()
    {
        double row = Least + 430 + 16;

        Assert.False(TopLineGeometry.ButtonsGoUnder(row, 430, 16, Least));
        Assert.True(TopLineGeometry.ButtonsGoUnder(row - 1, 430, 16, Least));
    }

    // A row not laid out yet has no width: the buttons stay where the markup puts them, beside.
    [Theory]
    [InlineData(0)]
    [InlineData(double.NaN)]
    public void A_row_not_laid_out_yet_keeps_the_buttons_beside(double rowWidth)
    {
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth, 430, 16, Least));
    }

    // A least width of the caller's own: the component info window's title keeps less than the "Contribute" tab's words.
    // The popup's first size as a Mac drew it - a row of 314, "Capture new baseline" and "Edit component" some 290 with
    // their spacing - leaves the title 16: under; "Edit component" alone, some 125, leaves it 181: beside.
    [Fact]
    public void A_least_width_of_its_own_decides_beside_or_under()
    {
        Assert.True(TopLineGeometry.ButtonsGoUnder(rowWidth: 314, buttonsWidth: 290, gap: 8, leastTextWidth: 160));
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth: 314, buttonsWidth: 125, gap: 8, leastTextWidth: 160));

        // The same row by the "Contribute" tab's least: under either way.
        Assert.True(TopLineGeometry.ButtonsGoUnder(rowWidth: 314, buttonsWidth: 125, gap: 8, leastTextWidth: Least));
    }

    // A row not laid out yet keeps the buttons beside whatever least the words keep.
    [Fact]
    public void A_row_not_laid_out_yet_keeps_the_buttons_beside_whatever_the_least()
    {
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth: 0, buttonsWidth: 290, gap: 8, leastTextWidth: 160));
    }

    // With no button shown there is nothing to move under the words, however narrow the row (code review, 2026-12-10: the
    // component info window's empty panel went under its title on a narrow column, its top margin a blank band there).
    [Theory]
    [InlineData(150)]
    [InlineData(5)]
    public void No_buttons_stay_beside_however_narrow_the_row(double rowWidth)
    {
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth, buttonsWidth: 0, gap: 8, leastTextWidth: 160));
        Assert.False(TopLineGeometry.ButtonsGoUnder(rowWidth, buttonsWidth: 0, gap: 16, leastTextWidth: Least));
    }

    // Buttons side by side: their widths and a spacing between each two - none between nothing, none after the last.
    [Theory]
    [InlineData(new double[0], 0)]
    [InlineData(new double[] { 125 }, 125)]
    [InlineData(new double[] { 159, 125 }, 290)]
    [InlineData(new double[] { 100, 50, 25 }, 187)]
    public void A_row_of_buttons_is_their_widths_and_a_spacing_between_each_two(double[] widths, double expected)
    {
        Assert.Equal(expected, TopLineGeometry.WidthOfRow(widths, spacing: 6));
    }
}
