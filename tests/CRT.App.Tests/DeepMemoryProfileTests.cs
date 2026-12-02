using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A model's deep memory as its values say it (DeepMemoryProfile, ScopeModelNumbers): the family CRT reads it by, its depths,
// screen, fastest rate, points a read and read speed - read as typed, each that cannot be read said; and the depth a pin's
// capture reads, the deepest within PinReadSeconds.
public sealed class DeepMemoryProfileTests
{
    // The owner's DS2202A as its values would be typed.
    [Fact]
    public void A_model_s_values_as_typed_make_its_profile()
    {
        DeepMemoryProfile? profile = DeepMemoryProfile.Read(
            "rigol ds", "14k, 140k, 1.4M, 14M, 56M", "14", "2GSa/s", "250k", "200KB/s", out IReadOnlyList<string> problems);

        Assert.Empty(problems);
        Assert.NotNull(profile);
        Assert.Equal(WaveformFamilies.RigolDs, profile.Family);
        Assert.Equal(SimulatedRigol.Ds2202A.Depths, profile.Depths);
        Assert.Equal(SimulatedRigol.Ds2202A with { Depths = profile.Depths }, profile);
    }

    // Each value missing or unreadable is said, and there is no profile.
    [Fact]
    public void Each_value_missing_or_unreadable_is_said()
    {
        DeepMemoryProfile? profile = DeepMemoryProfile.Read("Owon", "14k,lots", "", "fast", "0", "200 parsecs", out IReadOnlyList<string> problems);

        Assert.Null(profile);
        Assert.Equal(6, problems.Count);
        Assert.Contains(problems, problem => problem.Contains("\"Owon\"", StringComparison.Ordinal));
        Assert.Contains(problems, problem => problem.Contains("\"lots\"", StringComparison.Ordinal));
        Assert.Contains("Divisions across the screen: " + ScopeModelNumbers.DivisionsProblem, problems);
        Assert.Contains("Fastest sample rate: " + ScopeModelNumbers.SampleRateProblem, problems);
        Assert.Contains("Points a read: " + ScopeModelNumbers.PointsProblem, problems);
        Assert.Contains("Read speed: " + ScopeModelNumbers.ReadSpeedProblem, problems);
    }

    [Fact]
    public void No_family_chosen_is_said_as_that()
    {
        DeepMemoryProfile.Read("", "14k", "14", "2G", "250k", "200KB/s", out IReadOnlyList<string> problems);

        Assert.Equal("No way of reading its trace is chosen.", Assert.Single(problems));
    }

    // A pin's capture: the deepest memory read in 7.5 s or less - 1.4M on the DS2202A (7 s), 1.2M on a DS1000Z, and a
    // slower scope less; with none that quick, the least there is.
    [Fact]
    public void A_pin_s_capture_reads_the_deepest_memory_within_its_time()
    {
        Assert.Equal(1_400_000, SimulatedRigol.Ds2202A.PinDepth);
        Assert.Equal(1_200_000, (SimulatedRigol.Ds2202A with { Depths = [12_000, 120_000, 1_200_000, 12_000_000, 24_000_000] }).PinDepth);
        Assert.Equal(140_000, (SimulatedRigol.Ds2202A with { ReadBytesPerSecond = 100_000 }).PinDepth);
        Assert.Equal(14_000, (SimulatedRigol.Ds2202A with { ReadBytesPerSecond = 1_000 }).PinDepth);
        Assert.Equal(7, SimulatedRigol.Ds2202A.ReadSecondsOf(1_400_000), 9);
    }

    [Theory]
    [InlineData("14k", 14_000)]
    [InlineData("1.4M", 1_400_000)]
    [InlineData("1.4 m", 1_400_000)]
    [InlineData("250000", 250_000)]
    [InlineData("56M", 56_000_000)]
    public void Points_are_read_with_their_unit(string text, long points)
    {
        Assert.True(ScopeModelNumbers.TryParsePoints(text, out long read));
        Assert.Equal(points, read);
    }

    [Theory]
    [InlineData("")]
    [InlineData("1.5")]
    [InlineData("0")]
    [InlineData("-14k")]
    [InlineData("lots")]
    public void Points_that_are_no_whole_count_are_not_read(string text)
    {
        Assert.False(ScopeModelNumbers.TryParsePoints(text, out _));
    }

    [Theory]
    [InlineData("2GSa/s", 2e9)]
    [InlineData("500 MSa/s", 5e8)]
    [InlineData("2G", 2e9)]
    [InlineData("1e9", 1e9)]
    public void A_sample_rate_is_read_with_its_unit(string text, double rate)
    {
        Assert.True(ScopeModelNumbers.TryParseSampleRate(text, out double read));
        Assert.Equal(rate, read);
    }

    [Theory]
    [InlineData("200KB/s", 200_000)]
    [InlineData("1.5 MB/s", 1_500_000)]
    [InlineData("200000B/s", 200_000)]
    [InlineData("200kb", 200_000)]
    public void A_read_speed_is_read_with_its_unit_and_written_back(string text, double bytesPerSecond)
    {
        Assert.True(ScopeModelNumbers.TryParseBytesPerSecond(text, out double read));
        Assert.Equal(bytesPerSecond, read);
        Assert.True(ScopeModelNumbers.TryParseBytesPerSecond(ScopeModelNumbers.BytesPerSecondText(read), out double again));
        Assert.Equal(bytesPerSecond, again);
    }

    [Fact]
    public void A_read_speed_is_written_as_the_main_file_keeps_it()
    {
        Assert.Equal("198KB/s", ScopeModelNumbers.BytesPerSecondText(198_400));
        Assert.Equal("1.5MB/s", ScopeModelNumbers.BytesPerSecondText(1_500_000));
    }

    [Theory]
    [InlineData("14", true)]
    [InlineData("10", true)]
    [InlineData("3", false)]
    [InlineData("12.5", false)]
    [InlineData("", false)]
    public void Divisions_are_a_whole_number_a_screen_can_have(string text, bool read)
    {
        Assert.Equal(read, ScopeModelNumbers.TryParseDivisions(text, out _));
    }
}
