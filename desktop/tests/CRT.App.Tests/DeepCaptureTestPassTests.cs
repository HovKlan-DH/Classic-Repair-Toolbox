using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Test deep capture" passed on a model, as this computer keeps it (DeepCaptureTestPass; owner request, 2026-12-05: "the speed value
// from the test, that should be mandatory to pass, before "Deep capture" can be run"): what it measured counts only while the model's
// values are those it was tested with - its name aside - and only when it is what a test can measure.
public sealed class DeepCaptureTestPassTests
{
    private static readonly DeepCaptureMeasured Measured = new(14, 198_400);

    private static MainDocument.OscilloscopeRow Model() => RigolDsCommands.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Rigol",
        SeriesOrModel = "DS2202A",
        WaveformReading = "Rigol DS",
        MemoryDepths = "14k,140k,1.4M,14M,56M",
        FastestSampleRate = "2GSa/s",
        PointsPerRead = "250k",
    });

    [Fact]
    public void A_pass_counts_for_the_model_as_it_was_tested()
    {
        MainDocument.OscilloscopeRow model = Model();
        DeepCaptureTestPass pass = DeepCaptureTestPass.Of(model, Measured, new DateTime(2026, 12, 5, 10, 0, 0, DateTimeKind.Utc));

        Assert.Equal(Measured, pass.MeasuredFor(model));
        Assert.Equal(Measured, pass.MeasuredFor(Model()));
        Assert.Equal("2026-12-05T10:00:00Z", pass.PassedUtc);
    }

    // Any value changed - a box in "Edit my model", a published model updated - is tested again; a new name is not.
    [Fact]
    public void Any_value_changed_asks_for_the_test_again_but_a_new_name_does_not()
    {
        DeepCaptureTestPass pass = DeepCaptureTestPass.Of(Model(), Measured, DateTime.UtcNow);

        Assert.Null(pass.MeasuredFor(OscilloscopeModelRules.With(Model(), copy => copy.PointsPerRead = "125k")));
        Assert.Null(pass.MeasuredFor(OscilloscopeModelRules.With(Model(), copy => copy.QueryMemoryDepth = ":ACQ:MDEP?")));
        Assert.Equal(Measured, pass.MeasuredFor(OscilloscopeModelRules.With(Model(), copy =>
        {
            copy.Brand = "RIGOL";
            copy.SeriesOrModel = "My DS2202A";
        })));
    }

    // An empty value and one never written are the same value.
    [Fact]
    public void An_empty_value_is_one_never_written()
    {
        DeepCaptureTestPass pass = DeepCaptureTestPass.Of(Model(), Measured, DateTime.UtcNow);

        Assert.Equal(Measured, pass.MeasuredFor(OscilloscopeModelRules.With(Model(), copy => copy.ScreenDivisionsDown = string.Empty)));
    }

    // What a settings file says is checked as a test's measurement would be - a hand-edited file offers no deep capture of nonsense.
    [Theory]
    [InlineData(3, 198_400)]
    [InlineData(31, 198_400)]
    [InlineData(14, 0)]
    [InlineData(14, double.PositiveInfinity)]
    public void What_no_test_could_measure_counts_for_nothing(int divisions, double speed)
    {
        DeepCaptureTestPass kept = DeepCaptureTestPass.Of(Model(), Measured, DateTime.UtcNow) with { ScreenDivisions = divisions, ReadBytesPerSecond = speed };

        Assert.Null(kept.MeasuredFor(Model()));
    }
}
