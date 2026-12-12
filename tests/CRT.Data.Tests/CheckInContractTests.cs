using System.Net.Http;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// The launch check-in's form, which both ends share (2026-10-03). The server's side - reading this
// very form - is CRT.Server.Tests' CheckInFormReaderTests; this pins the form's shape.
// ###########################################################################################
public sealed class CheckInContractTests
{
    // *** THE FORM CRT HAS ALWAYS SENT, BYTE FOR BYTE. *** Every CRT already installed posts exactly
    // this to the old check-in address, which Apache forwards to the server - so a field renamed
    // here would still compile on both ends, and every older CRT's check-in would stop counting.
    [Fact]
    public async Task The_form_is_the_four_fields_CRT_has_always_sent_url_encoded()
    {
        using FormUrlEncodedContent form = CheckInContract.BuildForm("Windows", "Microsoft Windows 10.0.19045", "64-bit");

        Assert.Equal("application/x-www-form-urlencoded", form.Headers.ContentType!.MediaType);
        Assert.Equal(
            "control=CRT&osHighlevel=Windows&osVersion=Microsoft+Windows+10.0.19045&cpu=64-bit",
            await form.ReadAsStringAsync());
    }

    [Fact]
    public async Task A_missing_value_is_sent_empty_rather_than_left_out()
    {
        using FormUrlEncodedContent form = CheckInContract.BuildForm(null!, null!, null!);

        Assert.Equal("control=CRT&osHighlevel=&osVersion=&cpu=", await form.ReadAsStringAsync());
    }

    // ###########################################################################################
    // *** CRT 4.1's DAY NUMBER (owner request, 2026-12-12), ADDED LAST. *** The four fields stay as every installed CRT sends
    // them; the number goes after them, only when there is one.
    // ###########################################################################################
    [Fact]
    public async Task The_day_number_goes_after_the_four_fields()
    {
        string number = CheckInContract.NewDayNumber();
        using FormUrlEncodedContent form = CheckInContract.BuildForm("Windows", "Microsoft Windows 10.0.19045", "64-bit", number);

        Assert.Equal(
            "control=CRT&osHighlevel=Windows&osVersion=Microsoft+Windows+10.0.19045&cpu=64-bit&dayNumber=" + number,
            await form.ReadAsStringAsync());
    }

    // A day number is 32 lower-case hexadecimal digits, new every time - and only that is one.
    [Fact]
    public void A_new_day_number_is_32_lower_case_hex_digits_and_never_the_same()
    {
        var made = new HashSet<string>(StringComparer.Ordinal);

        for (int number = 0; number < 1000; number++)
        {
            string dayNumber = CheckInContract.NewDayNumber();

            Assert.Equal(CheckInContract.DayNumberLength, dayNumber.Length);
            Assert.True(CheckInContract.IsDayNumber(dayNumber));
            Assert.True(made.Add(dayNumber));
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("0123456789abcdef")]
    [InlineData("0123456789abcdef0123456789abcdef0")]
    [InlineData("0123456789ABCDEF0123456789ABCDEF")]
    [InlineData("0123456789abcdef0123456789abcdeg")]
    [InlineData("0123456789abcdef 123456789abcdef")]
    public void Only_a_day_number_as_CRT_makes_one_is_one(string? value)
    {
        Assert.False(CheckInContract.IsDayNumber(value));
        Assert.True(CheckInContract.IsDayNumber("0123456789abcdef0123456789abcdef"));
    }

    [Fact]
    public void The_route_sits_under_usage_beside_board_views()
    {
        Assert.Equal("usage/check-in", CheckInContract.PathUnderApi);
    }

    // ###########################################################################################
    // *** A CHECK-IN COUNTS FOR THE SERVER'S DAY, DANISH TIME (code review, 2026-12-12). *** The server counts a
    // sender once a day on its own local day; counted by the UTC day, a launch at 23:30 UTC and one at 00:10 UTC
    // were two days to CRT and one to the server. Each case is a moment either side of a midnight in Denmark, in
    // winter, in summer, and on both days the clocks change (2026: 29 March and 25 October).
    // ###########################################################################################
    [Theory]
    [InlineData("2026-12-12T22:59:00Z", "2026-12-12")]
    [InlineData("2026-12-12T23:00:00Z", "2026-12-13")]
    [InlineData("2026-12-12T23:30:00Z", "2026-12-13")]
    [InlineData("2026-12-13T00:10:00Z", "2026-12-13")]
    [InlineData("2026-07-01T21:59:00Z", "2026-07-01")]
    [InlineData("2026-07-01T22:00:00Z", "2026-07-02")]
    [InlineData("2026-03-28T23:30:00Z", "2026-03-29")]
    [InlineData("2026-03-29T00:59:00Z", "2026-03-29")]
    [InlineData("2026-03-29T22:30:00Z", "2026-03-30")]
    [InlineData("2026-10-24T22:30:00Z", "2026-10-25")]
    [InlineData("2026-10-25T22:30:00Z", "2026-10-25")]
    [InlineData("2026-12-31T23:30:00Z", "2027-01-01")]
    public void A_check_in_counts_for_the_servers_day(string moment, string day)
    {
        Assert.Equal(DateOnly.Parse(day, System.Globalization.CultureInfo.InvariantCulture), CheckInContract.DayOf(DateTimeOffset.Parse(moment, System.Globalization.CultureInfo.InvariantCulture)));
    }

    // The rule worked out by hand must be Denmark's: every hour of three years held against the time zone data of the
    // machine the tests run on ("Romance Standard Time" is Windows' name for the zone Copenhagen keeps).
    [Fact]
    public void The_servers_day_is_the_day_in_Copenhagen_every_hour_of_three_years()
    {
        Assert.True(
            TimeZoneInfo.TryFindSystemTimeZoneById("Europe/Copenhagen", out TimeZoneInfo? copenhagen) ||
            TimeZoneInfo.TryFindSystemTimeZoneById("Romance Standard Time", out copenhagen));

        for (var moment = new DateTimeOffset(2025, 1, 1, 0, 30, 0, TimeSpan.Zero); moment.Year < 2028; moment = moment.AddHours(1))
        {
            DateOnly expected = DateOnly.FromDateTime(TimeZoneInfo.ConvertTime(moment, copenhagen!).DateTime);
            Assert.Equal(expected, CheckInContract.DayOf(moment));
        }
    }
}
