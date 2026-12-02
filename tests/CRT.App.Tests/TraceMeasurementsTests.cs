using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What CRT measures from a trace's points (TraceMeasurements) - the same way for
// every oscilloscope. The traces are a Rigol's screen: 1400 points, 2 us apart (200 us/div across 14 divisions).
public sealed class TraceMeasurementsTests
{
    private const double SecondsPerPoint = 2e-6;

    // A 1 kHz square wave, 0 V and 3.3 V, starting low: 500 points a period, rising at 250, 750 and 1250.
    private static double[] Square(double noise = 0)
    {
        var volts = new double[1400];
        for (int i = 0; i < volts.Length; i++)
        {
            double level = i % 500 < 250 ? 0 : 3.3;
            volts[i] = level + (i % 2 == 0 ? noise : -noise);
        }

        return volts;
    }

    private static double[] Steady(double level) => Enumerable.Range(0, 1400).Select(i => level + (i % 3 - 1) * 0.05).ToArray();

    [Fact]
    public void A_square_wave_is_measured_as_its_levels_its_frequency_and_its_duty()
    {
        TraceMeasurements measured = TraceMeasurements.Of(TraceMeasurementsTests.Square(), SecondsPerPoint)!;

        Assert.Equal(3.3, measured.Maximum, 9);
        Assert.Equal(0, measured.Minimum, 9);
        Assert.Equal(3.3, measured.PeakToPeak, 9);
        Assert.Equal(650 * 3.3 / 1400, measured.Average, 9);
        Assert.Equal(3.3, measured.Top, 9);
        Assert.Equal(0, measured.Base, 9);
        Assert.Equal(1000, measured.Frequency!.Value, 6);
        Assert.Equal(0.5, measured.Duty!.Value, 9);
        Assert.Equal("Pulsing, 1 kHz, duty 50%", measured.Reading);
    }

    // Noise on a level is no edge: an edge counts once the trace is a tenth of the swing past the middle.
    [Fact]
    public void Noise_on_the_levels_is_counted_as_no_edge()
    {
        TraceMeasurements measured = TraceMeasurements.Of(TraceMeasurementsTests.Square(noise: 0.2), SecondsPerPoint)!;

        Assert.Equal(1000, measured.Frequency!.Value, 6);
    }

    [Theory]
    [InlineData(4.9, "High")]
    [InlineData(2.2, "High")]
    [InlineData(0.1, "Low")]
    [InlineData(-5, "Low")]
    [InlineData(1.4, "In between - floating or weak?")]
    public void A_steady_level_reads_in_TTL_levels(double level, string reading)
    {
        TraceMeasurements measured = TraceMeasurements.Of(TraceMeasurementsTests.Steady(level), SecondsPerPoint)!;

        Assert.Null(measured.Frequency);
        Assert.Equal(reading, measured.Reading);
    }

    // One edge on screen says no period.
    [Fact]
    public void A_single_edge_is_changing_with_no_frequency()
    {
        double[] step = Enumerable.Range(0, 1400).Select(i => i < 700 ? 0.0 : 5.0).ToArray();

        TraceMeasurements measured = TraceMeasurements.Of(step, SecondsPerPoint)!;

        Assert.Null(measured.Frequency);
        Assert.Equal("Changing", measured.Reading);
    }

    [Fact]
    public void Fewer_than_two_points_measure_nothing()
    {
        Assert.Null(TraceMeasurements.Of([], SecondsPerPoint));
        Assert.Null(TraceMeasurements.Of([1.0], SecondsPerPoint));
    }

    [Theory]
    [InlineData(1000, "1 kHz")]
    [InlineData(999.995, "999.995 Hz")]
    [InlineData(985248.4, "985.248 kHz")]
    [InlineData(1022727, "1.023 MHz")]
    [InlineData(15625, "15.625 kHz")]
    public void A_frequency_is_said_in_the_unit_people_use(double hertz, string text)
    {
        Assert.Equal(text, TraceMeasurements.FrequencyText(hertz));
    }
}
