using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A baseline's "Expected reading" from its deep capture (PinReadingWords), in the published baselines' words.
public sealed class PinReadingWordsTests
{
    // 1 ns a point, 0.04 V a code, 0 V at code 100.
    private static DeepTrace Trace(byte[] codes, double secondsPerPoint = 1e-9, double? counter = null)
    {
        var preamble = new WaveformPreamble(codes.Length, secondsPerPoint, -codes.Length / 2 * secondsPerPoint, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-6, 0, 1 / secondsPerPoint, "EDGE", "CHAN1", 1.5, "POS", "TD", [channel], CounterHertz: counter);
        return new DeepTrace(codes, preamble, settings, channel, codes.Length, 14);
    }

    private static DeepTrace Steady(double volts) => Trace(Enumerable.Repeat((byte)Math.Round(100 + (volts / 0.04)), 50_000).ToArray());

    // A square wave of 0 V and 3 V, `period` points each - the edges at `jitter` points from where they should be, every other one.
    private static DeepTrace Square(int period, int count = 500_000, int jitter = 0, double secondsPerPoint = 1e-9)
    {
        var codes = new byte[count];

        for (int i = 0; i < count; i++)
        {
            int late = (i / period) % 2 == 0 ? 0 : jitter;
            codes[i] = (byte)((i % period) - late >= 0 && (i % period) - late < period / 2 ? 175 : 100);
        }

        return Trace(codes, secondsPerPoint);
    }

    [Theory]
    [InlineData(0.1, "Output", "Low")]
    [InlineData(0.76, "Input", "Low")]
    [InlineData(1.4, "Input", "Floating")]
    [InlineData(3.6, "Output", "High")]
    [InlineData(5.0, null, "High")]
    [InlineData(0.04, "Ground", "0V (GND)")]
    [InlineData(0.04, " ground ", "0V (GND)")]
    [InlineData(1.2, "Ground", "Floating")]
    [InlineData(0.0, "Power", "Low")]
    [InlineData(4.8, "Power", "4.8V (+5VDC power rail)")]
    [InlineData(3.6, "Not connected", "Not connected")]
    public void A_steady_pin_reads_as_the_published_baselines_say_it(double volts, string? direction, string reading) =>
        Assert.Equal(reading, PinReadingWords.Of(Steady(volts), direction));

    // A supply is named by the rail it is near; near none, its voltage alone.
    [Theory]
    [InlineData(5.0, "5.0V (+5VDC power rail)")]
    [InlineData(5.5, "5.5V (+5VDC power rail)")]
    [InlineData(12.1, "12.1V (+12VDC power rail)")]
    [InlineData(9.4, "9.4V (+9VDC power rail)")]
    [InlineData(3.31, "3.3V (+3.3VDC power rail)")]
    [InlineData(-12.2, "-12.2V (-12VDC power rail)")]
    [InlineData(7.0, "7.0V")]
    [InlineData(24.0, "24.0V")]
    public void A_supply_is_its_voltage_and_the_rail_it_is_near(double volts, string words) =>
        Assert.Equal(words, PinReadingWords.Supply(volts));

    // Six digits, in the unit people say it in - as the published baselines write a clock.
    [Theory]
    [InlineData(1_022_720, "1.02272 MHz")]
    [InlineData(985_232, "985.232 kHz")]
    [InlineData(14_318_000, "14.3180 MHz")]
    [InlineData(50, "50.0000 Hz")]
    [InlineData(15_625.5, "15.6255 kHz")]
    [InlineData(0.5, "0.50000 Hz")]
    [InlineData(999_999.9996, "1.00000 MHz")]
    [InlineData(9_999_999.9, "10.0000 MHz")]
    [InlineData(99_999_999, "100.000 MHz")]
    public void A_frequency_has_six_digits(double hertz, string words) =>
        Assert.Equal(words, PinReadingWords.Frequency(hertz));

    // A regular clock is its frequency, in whatever culture CRT runs; anything else that changes pulses.
    [Fact]
    public void A_regular_clock_is_its_frequency_and_anything_else_that_changes_pulses()
    {
        Assert.Equal("1.00000 MHz", PinReadingWords.Of(Square(1000), "Output"));
        Assert.Equal("250.000 kHz", PinReadingWords.Of(Square(4000), null));

        // Every other edge late by a fifth of a period: a bus line, no clock.
        Assert.Equal("Pulsing", PinReadingWords.Of(Square(1000, jitter: 200), "Output"));

        // Only a few edges say nothing of the next ones.
        Assert.Equal("Pulsing", PinReadingWords.Of(Square(40_000), "Output"));

        // A ground or a supply that changes is told as it is.
        Assert.Equal("1.00000 MHz", PinReadingWords.Of(Square(1000), "Ground"));
    }

    // ###########################################################################################
    // A CLOCK'S FREQUENCY IS THE OSCILLOSCOPE'S OWN COUNTER'S where that is of this very clock (owner report, 2026-12-03: "stable on
    // 985.257 kHz, but it shows as 985.261 kHz"): the DS2202A's counter said 985,257.3 Hz where its memory's points are 985,261.4 Hz.
    // ###########################################################################################
    [Theory]
    [InlineData(985_257.3, "985.257 kHz")]
    // Not asked, or an oscilloscope with no counter: the recording's own.
    [InlineData(null, "985.261 kHz")]
    // Another signal's, or a counter halfway through counting: the recording's own.
    [InlineData(1_000_000.0, "985.261 kHz")]
    [InlineData(492_630.0, "985.261 kHz")]
    public void A_clocks_frequency_is_the_oscilloscopes_own(double? counter, string reading) =>
        Assert.Equal(reading, PinReadingWords.Of(Sine(985_261.4, counter), "Output"));

    // What is no clock is none by the counter either, which counts anything.
    [Fact]
    public void A_bus_line_pulses_whatever_the_counter_says() =>
        Assert.Equal("Pulsing", PinReadingWords.Of(new DeepTrace(
            Square(1000, jitter: 200).Codes, Sine(1e6, 1e6).Preamble, Sine(1e6, 1e6).Settings, Sine(1e6, 1e6).Channel, 500_000, 14), "Output"));

    // ###########################################################################################
    // By EVERY edge, never the first and the last alone: each is placed between two points, so one of them a nanosecond off was four hertz
    // of 985,257 - one flank halfway gone at the very start of a capture does that.
    // ###########################################################################################
    [Fact]
    public void A_clocks_frequency_is_by_every_edge_of_it()
    {
        DeepTrace clock = Sine(985_261.5, null);
        byte[] codes = [.. clock.Codes];
        int first = Array.FindIndex(codes, 800, code => code >= 137);

        // Its first whole edge 60 points - 30 ns - early.
        for (int i = first - 60; i < first; i++)
        {
            codes[i] = 140;
        }

        var late = new DeepTrace(codes, clock.Preamble, clock.Settings, clock.Channel, codes.Length, 14);
        TraceMeasurements measured = late.MeasureBetween(0, late.Count, 200_000)!;

        // By its first edge and its last it would be 42 Hz off.
        Assert.Equal(985_261.5, PinReadingWords.ClockOf(late, measured)!.Value, 2.0);
    }

    // A sine of 0.5 V to 2.5 V, 1.4 million points 0.5 ns apart - as the DS2202A captures 1 us/div.
    private static DeepTrace Sine(double hertz, double? counter)
    {
        var codes = new byte[1_400_000];

        for (int i = 0; i < codes.Length; i++)
        {
            codes[i] = (byte)Math.Round(137.5 + 25 * Math.Sin(2 * Math.PI * hertz * i * 5e-10));
        }

        return Trace(codes, 5e-10, counter);
    }

    [Theory]
    [InlineData("985.257 kHz", true)]
    [InlineData("1.02272 MHz ", true)]
    [InlineData("50.0000 Hz", true)]
    [InlineData("Pulsing", false)]
    [InlineData("High", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void A_frequency_is_told_from_the_other_readings(string? reading, bool isFrequency) =>
        Assert.Equal(isFrequency, PinReadingWords.IsFrequency(reading));

    // A bus line with gaps of its own, at random - the everyday pin.
    [Fact]
    public void A_bus_line_pulses()
    {
        var random = new Random(7);
        var codes = new byte[400_000];
        byte level = 100;

        for (int i = 0; i < codes.Length; i++)
        {
            level = i % 500 == 0 ? (byte)(random.Next(2) == 0 ? 100 : 175) : level;
            codes[i] = level;
        }

        Assert.Equal("Pulsing", PinReadingWords.Of(Trace(codes), "Output"));
    }

    // Which pins an automatic run captures though it feels nothing on them: near 0 V and still whatever is wrong with the board.
    [Theory]
    [InlineData("Ground", true)]
    [InlineData(" not connected ", true)]
    [InlineData("Input", false)]
    [InlineData("Power", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void A_pin_that_reads_as_the_air_is_known_by_the_pinout(string? direction, bool asTheAir) =>
        Assert.Equal(asTheAir, PinReadingWords.ReadsAsTheAir(direction));
}
