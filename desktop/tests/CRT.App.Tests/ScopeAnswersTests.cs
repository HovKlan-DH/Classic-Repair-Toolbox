using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// WHAT EVERY MAKER'S WAY OF READING SHARES (ScopeAnswers): an echoed header taken off an answer, a number read with its unit, a
// sign turned, and a scale handed on as Rigol's ten numbers. Every family but Rigol's reads through these, so a slip here is a
// wrong reading on four makers' scopes at once - and none of those scopes is here to show it.
// ###########################################################################################
public sealed class ScopeAnswersTests
{
    [Theory]
    [InlineData("C1:VDIV 1.00E+00V", "1.00E+00V")]
    [InlineData("TRMD AUTO", "AUTO")]
    [InlineData("SAST Trig'd", "Trig'd")]
    [InlineData("  TRMD   AUTO  ", "AUTO")]
    [InlineData("C1:TRIG_LEVEL 7.50E-01V", "7.50E-01V")]
    [InlineData("WFSU SP,10,NP,0,FP,0", "SP,10,NP,0,FP,0")]
    public void An_echoed_header_is_taken_off(string answer, string read)
    {
        Assert.Equal(read, ScopeAnswers.WithoutHeader(answer));
    }

    // What stands before the first space is a header only where it is a word that is no number: a number and its unit, written
    // apart, stay together.
    [Theory]
    [InlineData("1.00E+00V")]
    [InlineData("Trig'd")]
    [InlineData("5 V")]
    [InlineData("+1.0 V")]
    [InlineData("1E3 pts")]
    [InlineData("a-b c")]
    [InlineData("")]
    public void An_answer_with_no_header_is_as_it_was(string answer)
    {
        Assert.Equal(answer, ScopeAnswers.WithoutHeader(answer));
    }

    [Fact]
    public void No_answer_is_an_empty_one()
    {
        Assert.Equal(string.Empty, ScopeAnswers.WithoutHeader(null));
        Assert.Equal(string.Empty, ScopeAnswers.Number(null));
        Assert.Equal(string.Empty, ScopeAnswers.Negated(null));
        Assert.False(ScopeAnswers.TryNumber(null, prefixedByItself: true, out _));
    }

    [Theory]
    [InlineData("1.00E+00V", "1")]
    [InlineData("+1.0E+0", "1")]
    [InlineData("500mV", "0.5")]
    [InlineData("5.00E-04S", "0.0005")]
    [InlineData("1.00GSa/s", "1000000000")]
    [InlineData("14Mpts", "14000000")]
    [InlineData("500.0kSa", "500000")]
    [InlineData("985kHz", "985000")]
    [InlineData("1MHz", "1000000")]
    [InlineData("1.4E+06", "1400000")]
    [InlineData("1e5", "100000")]
    [InlineData("-3.5V", "-3.5")]
    [InlineData("1 V", "1")]
    [InlineData("2 mV", "0.002")]
    [InlineData("1uS", "1E-06")]
    [InlineData("2us", "2E-06")]
    [InlineData("4nS", "4E-09")]
    [InlineData("  7.5E-01  ", "0.75")]
    public void A_number_is_read_plain_whatever_unit_and_prefix_follow_it(string answer, string read)
    {
        Assert.Equal(read, ScopeAnswers.Number(answer));
    }

    // The older command sets write their units in capitals, and no scope answers megavolts or megaseconds: "MV" is millivolts and
    // "MS" milliseconds, while samples, points and hertz in millions stay millions.
    [Theory]
    [InlineData("2.00MV", "0.002")]
    [InlineData("5MS", "0.005")]
    [InlineData("500MSa/s", "500000000")]
    [InlineData("14MSa", "14000000")]
    [InlineData("1.4Mpts", "1400000")]
    [InlineData("10MHz", "10000000")]
    public void A_capital_M_is_a_thousandth_of_volts_and_seconds_and_a_million_of_anything_else(string answer, string read)
    {
        Assert.Equal(read, ScopeAnswers.Number(answer));
    }

    [Theory]
    [InlineData("AUTO")]
    [InlineData("V")]
    [InlineData("1e")]
    [InlineData("1.2.3")]
    [InlineData("--5")]
    [InlineData("5-3")]
    [InlineData("1kkV")]
    [InlineData("5xV")]
    [InlineData("1E400")]
    [InlineData("Trig'd")]
    public void What_is_no_number_stays_as_the_scope_said_it(string answer)
    {
        Assert.Equal(answer, ScopeAnswers.Number(answer));
        Assert.False(ScopeAnswers.TryNumber(answer, prefixedByItself: false, out _));
    }

    // "14M" is a memory depth as Siglent's older series answer it - a number only where the one asking says a prefix may stand
    // alone, as "5m" from anywhere else would be read as five thousandths of nothing.
    [Theory]
    [InlineData("14M", 14_000_000)]
    [InlineData("140K", 140_000)]
    [InlineData("1.4M", 1_400_000)]
    [InlineData("7k", 7_000)]
    [InlineData("70", 70)]
    public void A_prefix_by_itself_counts_only_where_it_is_asked_for(string answer, double value)
    {
        Assert.True(ScopeAnswers.TryNumber(answer, prefixedByItself: true, out double read));
        Assert.Equal(value, read);

        if (answer.Any(char.IsLetter))
        {
            Assert.False(ScopeAnswers.TryNumber(answer, prefixedByItself: false, out _));
            Assert.Equal(answer, ScopeAnswers.Number(answer));
        }

        Assert.Equal(value.ToString(System.Globalization.CultureInfo.InvariantCulture), ScopeAnswers.Number(answer, prefixedByItself: true));
    }

    [Theory]
    [InlineData("1.5", "-1.5")]
    [InlineData("-2.00E+00V", "2")]
    [InlineData("500mV", "-0.5")]
    [InlineData("0", "0")]
    [InlineData("0.00E+00", "0")]
    [InlineData("-0.0V", "0")]
    [InlineData("OFF", "OFF")]
    public void A_sign_is_turned_and_nothing_is_never_minus_nothing(string answer, string read)
    {
        Assert.Equal(read, ScopeAnswers.Negated(answer));
    }

    // A family hands its scale on as the ten numbers a Rigol answers, which the one reader of scales (WaveformPreamble) takes.
    [Fact]
    public void A_scale_handed_on_is_read_back_as_the_same_scale()
    {
        string preamble = ScopeAnswers.Preamble(
            points: 1400, xIncrement: 1e-7, xOrigin: -7e-5, xReference: 0, yIncrement: 0.04, yOrigin: -75, yReference: 127);

        Assert.Equal("0,0,1400,1,1E-07,-7E-05,0,0.04,-75,127", preamble);
        Assert.Equal(new WaveformPreamble(1400, 1e-7, -7e-5, 0, 0.04, -75, 127), WaveformPreamble.TryParse(preamble));
    }

    [Fact]
    public void A_pulse_is_said_in_rigols_four_words()
    {
        Assert.Equal("PGR", ScopeAnswers.PulseOf(high: true, longer: true));
        Assert.Equal("PLES", ScopeAnswers.PulseOf(high: true, longer: false));
        Assert.Equal("NGR", ScopeAnswers.PulseOf(high: false, longer: true));
        Assert.Equal("NLES", ScopeAnswers.PulseOf(high: false, longer: false));
    }

    [Fact]
    public void A_word_is_one_of_several_capitals_and_spaces_aside()
    {
        Assert.True(ScopeAnswers.Is(" auto ", "AUTO", "NORM"));
        Assert.True(ScopeAnswers.Is("Norm", "AUTO", "NORM"));
        Assert.False(ScopeAnswers.Is("AUTOMATIC", "AUTO", "NORM"));
        Assert.False(ScopeAnswers.Is(null, "AUTO"));
        Assert.False(ScopeAnswers.Is("AUTO"));
    }
}
