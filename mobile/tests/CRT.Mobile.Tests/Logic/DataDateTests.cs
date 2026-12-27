using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class DataDateTests
{
    // "The date should be shown in this format: 2026-December-1" (owner request, 2026-12-11).
    [Theory]
    [InlineData("2026-November-22", "Data from 2026-November-22")]
    [InlineData(" 2026-December-1 ", "Data from 2026-December-1")]
    [InlineData("2026-12-01", "Data from 2026-December-1")]
    [InlineData("2026-Dec-1", "Data from 2026-December-1")]
    [InlineData("Winter 2026", "Data from Winter 2026")]
    public void A_boards_date_is_said_as_year_month_and_day(string revisionDate, string shown)
    {
        Assert.Equal(shown, DataDate.TextOf(revisionDate));
    }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    public void A_board_with_no_date_says_none(string revisionDate)
    {
        Assert.Null(DataDate.TextOf(revisionDate));
    }
}
