using System.Text;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// One reading of a Rigol for the live screen (VirtualScopeReader), against a fake oscilloscope that answers
// from a table - the answers a DS2202A gave on 2026-11-30 - and records what it was sent. What goes down the wire matters:
// only the waveform reader may be changed, and a reading as fast as can be asks for nothing it already knows.
public sealed class VirtualScopeReaderTests
{
    private const string Preamble = "0,0,1400,1,2.000000e-06,-1.400000e-03,0,8.000000e-02,-75,127";

    private sealed class FakeRigol : IScopeClient
    {
        public Dictionary<string, string> Answers { get; } = new()
        {
            [":TIMebase:SCALe?"] = "2.000000e-04",
            [":TIMebase:OFFSet?"] = "0.000000e+00",
            [":ACQuire:SRATe?"] = "2.000000e+09",
            [":TRIGger:MODE?"] = "EDGE",
            [":TRIGger:EDGe:SOURce?"] = "CHAN1",
            [":TRIGger:EDGe:LEVel?"] = "1.750000e+00",
            [":TRIGger:EDGe:SLOPe?"] = "POS",
            [":TRIGger:STATus?"] = "TD",
            [":CHANnel1:DISPlay?"] = "1",
            [":CHANnel1:SCALe?"] = "2.000000e+00",
            [":CHANnel1:OFFSet?"] = "-6.000000e+00",
            [":CHANnel1:COUPling?"] = "DC",
            [":WAVeform:PREamble?"] = Preamble,
        };

        public List<string> Sent { get; } = new();

        public byte[] Points { get; set; } = [52, 127];

        public async Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
        }

        // A query the table does not hold fails the test: a real one would never be answered.
        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
            return this.Answers.TryGetValue(commandText, out string? answer)
                ? answer
                : throw new InvalidOperationException($"Not asked of a Rigol: {commandText}");
        }

        public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
            string length = this.Points.Length.ToString("D9");
            return [.. Encoding.ASCII.GetBytes("#9" + length), .. this.Points];
        }
    }

    [Fact]
    public async Task A_first_reading_has_the_settings_and_the_volts_of_each_channel_shown()
    {
        var rigol = new FakeRigol();

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol).ReadFrameAsync(readSettings: false, CancellationToken.None);

        VirtualScopeSettings settings = frame.Settings;
        Assert.Equal(2e-4, settings.SecondsPerDivision, 12);
        Assert.Equal(2e9, settings.SampleRate);
        Assert.Equal("CHAN1", settings.TriggerSource);
        Assert.Equal(1.75, settings.TriggerLevel);
        Assert.Equal("POS", settings.TriggerSlope);
        Assert.Equal("TD", settings.TriggerStatus);

        VirtualScopeChannel channel = Assert.Single(frame.Channels);
        Assert.Equal(1, channel.Settings.Number);
        Assert.Equal(2, channel.Settings.VoltsPerDivision);
        Assert.Equal(-6, channel.Settings.Offset);
        Assert.Equal("DC", channel.Settings.Coupling);
        Assert.Equal(0, channel.Volts[0], 9);
        Assert.Equal(6.0, channel.Volts[1], 9);
    }

    // As fast as can be: once the settings are known, a reading of one channel is one query.
    [Fact]
    public async Task A_reading_without_the_settings_asks_only_for_the_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol);
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        rigol.Sent.Clear();

        await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);

        Assert.Equal([":WAVeform:DATA?"], rigol.Sent);
    }

    // Channel 1 only (owner decision, 2026-11-30: "Do not use channel 2 - I do not use that"): nothing is asked of another
    // channel - the DS2202A, its channel 2 switched off, answered 0 V/div for its scale, and its network port hung on that
    // value sent back.
    [Fact]
    public async Task Nothing_is_asked_of_any_channel_but_channel_1()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol);

        VirtualScopeFrame frame = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);
        await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal([1], frame.Channels.Select(channel => channel.Settings.Number));
        Assert.DoesNotContain(rigol.Sent, sent => sent.Contains("CHANnel2", StringComparison.OrdinalIgnoreCase)
            || sent.Contains("CHAN2", StringComparison.OrdinalIgnoreCase));
    }

    // Only the waveform reader is set, and what it was is handed back to be put back.
    [Fact]
    public async Task Preparing_sets_the_waveform_reader_and_hands_back_how_it_was()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":WAVeform:SOURce?"] = "CHAN2";
        rigol.Answers[":WAVeform:MODE?"] = "RAW";
        rigol.Answers[":WAVeform:FORMat?"] = "WORD";

        IReadOnlyList<string> putBack = await new VirtualScopeReader(rigol).PrepareAsync(CancellationToken.None);

        Assert.Equal([":WAVeform:SOURce CHAN2", ":WAVeform:MODE RAW", ":WAVeform:FORMat WORD"], putBack);
        Assert.Equal(
            [":WAVeform:SOURce?", ":WAVeform:MODE?", ":WAVeform:FORMat?", ":WAVeform:MODE NORMal", ":WAVeform:FORMat BYTE"],
            rigol.Sent);
    }

    // A trigger that is no edge has no edge's source, level or slope to ask - and asks none.
    [Fact]
    public async Task A_trigger_other_than_an_edge_is_read_as_its_mode_alone()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:MODE?"] = "PULS";

        VirtualScopeFrame frame = await new VirtualScopeReader(rigol).ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Equal("PULS", frame.Settings.TriggerMode);
        Assert.Null(frame.Settings.TriggerLevel);
        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":TRIGger:EDGe", StringComparison.Ordinal));
    }

    // Read more often than it takes new traces, a DS2202A sends the same points again (2026-11-30): those are no new trace.
    [Fact]
    public async Task A_reading_with_the_points_of_the_one_before_has_the_same_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol);
        VirtualScopeFrame first = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        VirtualScopeFrame again = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);
        rigol.Points = [52, 128];
        VirtualScopeFrame changed = await reader.ReadFrameAsync(readSettings: false, CancellationToken.None);

        Assert.True(again.HasSamePointsAs(first));
        Assert.False(changed.HasSamePointsAs(again));
        Assert.False(first.HasSamePointsAs(null));
    }

    // Channel 1 switched off leaves no trace to draw: that is no longer the same points.
    [Fact]
    public async Task Channel_1_switched_off_is_no_longer_the_same_points()
    {
        var rigol = new FakeRigol();
        var reader = new VirtualScopeReader(rigol);
        VirtualScopeFrame shown = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        rigol.Answers[":CHANnel1:DISPlay?"] = "0";
        VirtualScopeFrame off = await reader.ReadFrameAsync(readSettings: true, CancellationToken.None);

        Assert.Empty(off.Channels);
        Assert.False(off.HasSamePointsAs(shown));
    }

    // Asked at every reading while a capture waits for the probe.
    [Fact]
    public async Task The_trigger_status_is_read_as_the_oscilloscope_says_it()
    {
        var rigol = new FakeRigol();
        rigol.Answers[":TRIGger:STATus?"] = "AUTO";

        Assert.Equal("AUTO", await new VirtualScopeReader(rigol).ReadTriggerStatusAsync(CancellationToken.None));
        Assert.Equal([":TRIGger:STATus?"], rigol.Sent);
    }

    [Theory]
    [InlineData(":TIMebase:SCALe?", "not a number")]
    [InlineData(":WAVeform:PREamble?", "0,0,1400")]
    public async Task An_answer_that_cannot_be_read_ends_the_reading(string query, string answer)
    {
        var rigol = new FakeRigol();
        rigol.Answers[query] = answer;

        await Assert.ThrowsAsync<InvalidOperationException>(
            () => new VirtualScopeReader(rigol).ReadFrameAsync(readSettings: true, CancellationToken.None));
    }
}
