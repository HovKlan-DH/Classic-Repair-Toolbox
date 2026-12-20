using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// WHAT BOTH OF SIGLENT'S COMMAND SETS SHARE (Siglent): the trigger's status in the words its screen shows, a channel as "C1", a
// memory depth as a word, how far a long record is thinned for the live screen, and points as signed bytes.
// ###########################################################################################
public sealed class SiglentTests
{
    [Theory]
    [InlineData("Trig'd", "TD")]
    [InlineData("TRIG'D", "TD")]
    [InlineData("Auto", "AUTO")]
    [InlineData("Ready", "WAIT")]
    [InlineData("Arm", "WAIT")]
    [InlineData("Stop", "STOP")]
    [InlineData("FStop", "STOP")]
    [InlineData("Roll", "RUN")]
    [InlineData("Something new", "RUN")]
    [InlineData("  stop ", "STOP")]
    [InlineData("", "")]
    public void The_screens_word_for_its_state_is_a_trigger_status(string answer, string status)
    {
        Assert.Equal(status, Siglent.StatusOf(answer));
    }

    [Theory]
    [InlineData("C1", "CHAN1")]
    [InlineData("c2", "CHAN2")]
    [InlineData(" C4 ", "CHAN4")]
    [InlineData("EX", "EX")]
    [InlineData("LINE", "LINE")]
    [InlineData("C10", "C10")]
    [InlineData("CX", "CX")]
    public void A_channel_is_named_as_rigol_names_it(string answer, string channel)
    {
        Assert.Equal(channel, Siglent.ChannelOf(answer));
    }

    [Theory]
    [InlineData("ON", "1")]
    [InlineData("on", "1")]
    [InlineData("1", "1")]
    [InlineData("OFF", "0")]
    [InlineData("0", "0")]
    [InlineData(" maybe ", "maybe")]
    public void A_channel_shown_is_1_and_one_hidden_0(string answer, string shown)
    {
        Assert.Equal(shown, Siglent.ShownOf(answer));
    }

    // The words a depth is set by - the newer series write a thousand "k", the older "K" - with no digits a word does not need.
    [Theory]
    [InlineData("100000", "k", "100k")]
    [InlineData("1250000", "k", "1.25M")]
    [InlineData("14000", "K", "14K")]
    [InlineData("1400000", "K", "1.4M")]
    [InlineData("2.5E+06", "k", "2.5M")]
    [InlineData("1000000000", "k", "1G")]
    [InlineData("700", "k", "700")]
    [InlineData("0", "k", "0")]
    [InlineData(" 20000 ", "k", "20k")]
    public void A_number_of_points_is_written_as_the_word_of_a_depth(string points, string kilo, string word)
    {
        Assert.Equal(word, Siglent.DepthWord(points, kilo));
    }

    [Theory]
    [InlineData("14M")]
    [InlineData("AUTO")]
    [InlineData("-5")]
    [InlineData("NaN")]
    public void What_is_no_number_of_points_stays_as_it_was(string value)
    {
        Assert.Equal(value, Siglent.DepthWord(value, "k"));
    }

    // Every which point is sent so that the live screen gets at most 1,400 of them - rounded up, as rounding down would send more.
    [Theory]
    [InlineData(1_400, 1_400, 1)]
    [InlineData(700, 1_400, 1)]
    [InlineData(1_401, 1_400, 2)]
    [InlineData(14_000, 1_400, 10)]
    [InlineData(140_000, 1_400, 100)]
    [InlineData(40_000, 1_400, 29)]
    [InlineData(0, 1_400, 1)]
    public void A_record_is_thinned_until_no_more_points_come_than_the_screen_takes(long points, int atMost, long every)
    {
        Assert.Equal(every, Siglent.ThinnedBy(points, atMost));
        Assert.True((points + every - 1) / every <= atMost);
    }

    // A signed byte's 0 is the middle of the screen: 128 added to each puts it at code 128, least to most as an unsigned byte.
    [Fact]
    public void Signed_bytes_become_codes_with_the_middle_of_the_screen_at_128()
    {
        byte[] signed = [0x80, 0xFF, 0x00, 0x01, 0x7F];

        Assert.Equal(new byte[] { 0, 127, 128, 129, 255 }, Siglent.Unsigned(signed));
        Assert.Equal(new byte[] { 0x80, 0xFF, 0x00, 0x01, 0x7F }, signed);
        Assert.Equal(128, Siglent.MiddleCode);
    }
}
