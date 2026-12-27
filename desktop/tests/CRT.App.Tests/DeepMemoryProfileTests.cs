using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A model's deep memory as its values say it (DeepMemoryProfile, ScopeModelNumbers): the family CRT reads it by, its depths,
// fastest rate, points a read and divisions down - read as typed, each that cannot be read said with the box it is about - with
// the divisions across and the read speed "Test deep capture" MEASURED, which are no values of a model since 2026-12-05 (owner
// request: "it can be measured, and then it will use that"); and the depth a pin's capture reads, the deepest within PinReadSeconds.
public sealed class DeepMemoryProfileTests
{
    // What the test measured on the owner's DS2202A.
    private static readonly DeepCaptureMeasured Measured = new(14, 200_000);

    // The owner's DS2202A as its values would be typed.
    [Fact]
    public void A_model_s_values_as_typed_make_its_profile()
    {
        DeepMemoryProfile? profile = DeepMemoryProfile.Read(
            "rigol ds", "14k, 140k, 1.4M, 14M, 56M", "2GSa/s", "250k", null, Measured, out IReadOnlyList<DeepValueProblem> problems);

        Assert.Empty(problems);
        Assert.NotNull(profile);
        Assert.Equal(WaveformFamilies.RigolDs, profile.Family);
        Assert.Equal(SimulatedRigol.Ds2202A.Depths, profile.Depths);
        Assert.Equal(SimulatedRigol.Ds2202A with { Depths = profile.Depths }, profile);
    }

    // The divisions across and the read speed are the test's, whatever the scope.
    [Fact]
    public void The_divisions_across_and_the_read_speed_are_what_was_measured()
    {
        DeepMemoryProfile profile = DeepMemoryProfile.Read(
            "Rigol DS", "12k,1.2M", "1GSa/s", "250k", null, new DeepCaptureMeasured(12, 95_000), out _)!;

        Assert.Equal((12, 95_000d), (profile.ScreenDivisions, profile.ReadBytesPerSecond));
    }

    // Each value missing or unreadable is said, with the box it is about, and there is no profile.
    [Fact]
    public void Each_value_missing_or_unreadable_is_said()
    {
        DeepMemoryProfile? profile = DeepMemoryProfile.Read("Owon", "14k,lots", "fast", "0", "few", Measured, out IReadOnlyList<DeepValueProblem> problems);

        Assert.Null(profile);
        Assert.Equal(
            [ScopeModelFields.FamilyKey, ScopeModelFields.DepthsKey, ScopeModelFields.SampleRateKey, ScopeModelFields.PointsPerReadKey, ScopeModelFields.DivisionsDownKey],
            problems.Select(problem => Assert.Single(problem.Keys)));
        List<string> said = problems.Select(problem => problem.Text).ToList();
        Assert.Contains(said, problem => problem.Contains("\"Owon\"", StringComparison.Ordinal));
        Assert.Contains(said, problem => problem.Contains("\"lots\"", StringComparison.Ordinal));
        Assert.Contains("Y-axis divisions: " + ScopeModelNumbers.DivisionsDownProblem, said);
        Assert.Contains("Fastest sample rate: " + ScopeModelNumbers.SampleRateProblem, said);
        Assert.Contains("Points a read: " + ScopeModelNumbers.PointsProblem, said);
    }

    // Most oscilloscopes' screens are 8 divisions high, so nothing typed is 8 - and what is typed is as many (owner question, 2026-12-03).
    [Theory]
    [InlineData(null, 8)]
    [InlineData(" ", 8)]
    [InlineData("10", 10)]
    public void The_divisions_down_the_screen_are_8_unless_the_model_says_otherwise(string? typed, int divisions) =>
        Assert.Equal(divisions, DeepMemoryProfile.Read("Rigol DS", "14k", "2G", "250k", typed, Measured, out _)!.DivisionsDown);

    [Fact]
    public void No_family_chosen_is_said_as_that()
    {
        DeepMemoryProfile.Read("", "14k", "2G", "250k", "10", Measured, out IReadOnlyList<DeepValueProblem> problems);

        Assert.Equal("No way of reading its trace is chosen.", Assert.Single(problems).Text);
    }

    // A pin's capture: the deepest memory read in 12 s or less - 1.4M on the DS2202A (7 to 8 s), 1.2M on a DS1000Z, and a
    // slower scope less; with none that quick, the least there is.
    //
    // 1.4M at every speed the DS2202A was measured to read at (owner decision, 2026-12-01, kept 2026-12-02): with 7.5 s as the limit and
    // "182KB/s" in the owner's own model, a whole run was captured at 140k and nothing said so.
    [Fact]
    public void A_pin_s_capture_reads_the_deepest_memory_within_its_time()
    {
        Assert.Equal(1_400_000, SimulatedRigol.Ds2202A.PinDepth);
        Assert.Equal(1_400_000, (SimulatedRigol.Ds2202A with { ReadBytesPerSecond = 182_000 }).PinDepth);
        Assert.Equal(1_400_000, (SimulatedRigol.Ds2202A with { ReadBytesPerSecond = 150_000 }).PinDepth);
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

    // How "Test deep capture" says the speed it measured.
    [Fact]
    public void A_read_speed_is_said_with_its_unit()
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
