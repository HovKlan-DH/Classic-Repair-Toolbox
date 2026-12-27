using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Try it" beside a deep capture's value (DeepValueTrial; owner request, 2026-12-03): what the oscilloscope says of it - nothing filled in,
// and everything set put back.
public sealed class DeepValueTrialTests
{
    // Rigol's commands in it, as a model of the user's own read as Rigol DS gets them (RigolDsCommands).
    private static MainDocument.OscilloscopeRow Model(string? family = "Rigol DS", string? depths = "14k,1.4M", string? rate = "2GSa/s") =>
        RigolDsCommands.Filled(new()
        {
            Brand = "Rigol",
            SeriesOrModel = "Mine",
            WaveformReading = family,
            MemoryDepths = depths,
            FastestSampleRate = rate,
        });

    private static Task<ScopeTrialOutcome> Try(IScopeClient scope, string key, MainDocument.OscilloscopeRow model) =>
        DeepValueTrial.TryAsync(scope, model, key, CancellationToken.None);

    [Fact]
    public void Only_the_values_a_scope_can_be_asked_have_Try_it()
    {
        Assert.Equal(
            [ScopeModelFields.FamilyKey, ScopeModelFields.DepthsKey, ScopeModelFields.SampleRateKey],
            ScopeModelFields.All.Where(DeepValueTrial.CanTry).Select(field => field.Key));
    }

    // CRT knows what to ask by how its points are read: with that not chosen, nothing is sent.
    [Fact]
    public async Task Nothing_is_asked_before_the_way_of_reading_is_chosen()
    {
        var rigol = new SimulatedRigol();

        foreach (string key in ScopeModelFields.All.Where(DeepValueTrial.CanTry).Select(field => field.Key))
        {
            Assert.Equal(new ScopeTrialOutcome(false, DeepValueTrial.NoFamily), await Try(rigol, key, Model(family: " ")));
            Assert.Equal(new ScopeTrialOutcome(false, DeepValueTrial.NoFamily), await Try(rigol, key, Model(family: "Owon")));
        }

        Assert.Empty(rigol.Sent);
    }

    // Each is tried by the model's own commands (owner request, 2026-12-04: "do not use any builtin commands") - one it needs and lacks is
    // named, and nothing is asked.
    [Theory]
    [InlineData(ScopeModelFields.FamilyKey, ScopeCommand.QueryWaveformPreamble, "Read waveform scale")]
    [InlineData(ScopeModelFields.DepthsKey, ScopeCommand.SetMemoryDepth, "Set memory depth")]
    [InlineData(ScopeModelFields.SampleRateKey, ScopeCommand.QuerySampleRate, "Read sample rate")]
    public async Task A_command_it_needs_and_lacks_is_named_and_nothing_asked(string key, ScopeCommand lacking, string label)
    {
        var rigol = new SimulatedRigol();
        MainDocument.OscilloscopeRow model = Model();
        ScopeModelFields.Of(lacking).Set(model, string.Empty);

        Assert.Equal(new ScopeTrialOutcome(false, $"Fill in the command \"{label}\"."), await Try(rigol, key, model));
        Assert.Empty(rigol.Sent);
    }

    [Fact]
    public async Task The_way_of_reading_is_tried_by_the_scale_it_says()
    {
        Assert.True((await Try(new SimulatedRigol(), ScopeModelFields.FamilyKey, Model())).Worked);

        ScopeTrialOutcome other = await Try(new OneAnswer("WFMPRE 1,2"), ScopeModelFields.FamilyKey, Model());
        Assert.False(other.Worked);
        Assert.Contains("\"WFMPRE 1,2\"", other.Reply, StringComparison.Ordinal);
    }

    // Every depth typed is set and read back, the one found put back - and a scope found stopped is stopped again.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Each_memory_depth_typed_is_set_and_the_one_found_put_back(bool running)
    {
        var rigol = new SimulatedRigol { Running = running };

        ScopeTrialOutcome taken = await Try(rigol, ScopeModelFields.DepthsKey, Model());
        Assert.True(taken.Worked, taken.Reply);
        Assert.Contains("56M", taken.Reply, StringComparison.Ordinal);
        Assert.Equal(("56000000", running), (rigol.State[":ACQuire:MDEPth?"], rigol.Running));

        ScopeTrialOutcome refused = await Try(rigol, ScopeModelFields.DepthsKey, Model(depths: "14k,28k,1.4M"));
        Assert.False(refused.Worked);
        Assert.Contains("28k points: the scope kept 14k points.", refused.Reply, StringComparison.Ordinal);
        Assert.DoesNotContain("1.4M points:", refused.Reply, StringComparison.Ordinal);
        Assert.Equal(("56000000", running), (rigol.State[":ACQuire:MDEPth?"], rigol.Running));
    }

    // With none typed it says the depth it is at - and sets nothing.
    [Theory]
    [InlineData("")]
    [InlineData("many")]
    public async Task With_no_depths_typed_it_says_the_one_it_is_at(string typed)
    {
        var rigol = new SimulatedRigol();

        ScopeTrialOutcome outcome = await Try(rigol, ScopeModelFields.DepthsKey, Model(depths: typed));

        Assert.False(outcome.Worked);
        Assert.Contains("56M", outcome.Reply, StringComparison.Ordinal);
        Assert.Equal([":ACQuire:MDEPth?"], rigol.Sent);
    }

    [Theory]
    [InlineData("2GSa/s", "2.000000e+09", true, "It samples at 2 GSa/s as it is set now.")]
    [InlineData("2GSa/s", "1.000000e+09", true, "It samples at 1 GSa/s as it is set now - its fastest time per division shows its fastest rate.")]
    [InlineData("1GSa/s", "2.000000e+09", false, "It samples at 2 GSa/s as it is set now, faster than typed.")]
    [InlineData("", "2.000000e+09", false, "It samples at 2 GSa/s as it is set now - set its time per division to the fastest with only channel 1 on, and try again: that is the number.")]
    [InlineData("2GSa/s", "?", false, "The scope answered \"?\", which is no sample rate CRT can read.")]
    public async Task The_sample_rate_says_what_it_samples_at_now(string typed, string answer, bool right, string reply) =>
        Assert.Equal(new ScopeTrialOutcome(right, reply), await Try(new OneAnswer(answer), ScopeModelFields.SampleRateKey, Model(rate: typed)));

    private sealed class OneAnswer(string answer) : IScopeClient
    {
        public Task SendAsync(string commandText, CancellationToken cancellationToken) => Task.CompletedTask;

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => Task.FromResult(answer);

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => Task.FromResult(Array.Empty<byte>());
    }
}
