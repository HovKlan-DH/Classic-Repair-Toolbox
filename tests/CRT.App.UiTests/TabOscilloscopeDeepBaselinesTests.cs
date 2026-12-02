using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// The live screen and the deep captures of "Capture from oscilloscope pin-by-pin" over the "Oscilloscope" tab's one session
// (TabOscilloscope.DeepBaselines.cs) - with a simulated DS2202A.
[Collection("HeadlessUi")]
public sealed class TabOscilloscopeDeepBaselinesTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public TabOscilloscopeDeepBaselinesTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings.json", "{}"));

        MainDocument.OscilloscopeRow deep = Model("DS2000A");
        deep.WaveformReading = "Rigol DS";
        deep.MemoryDepths = "14k,140k,1.4M";
        deep.ScreenDivisions = "14";
        deep.FastestSampleRate = "2GSa/s";
        deep.PointsPerRead = "250k";
        deep.ReadSpeed = "200KB/s";
        deep.ForceTrigger = ":TFORce";

        string main = MainFiles.Write(
            this.thisWorkspace.Root,
            [new MainFiles.Board("Commodore/C64/250407", "C64", "250407")],
            [deep, Model("DS1000Z")]);

        DataManager.LoadFrom(this.thisWorkspace.Root, main, this.thisWorkspace.Path_("own-oscilloscopes.json"));
    }

    public void Dispose()
    {
        DataManager.LoadFrom(this.thisWorkspace.Root, "does-not-exist.json");
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings-after.json", "{}"));
        this.thisWorkspace.Dispose();
    }

    private static MainDocument.OscilloscopeRow Model(string series) => new()
    {
        Brand = "Rigol",
        SeriesOrModel = series,
        Port = "5555",
        Identify = "*IDN?",
        TimeDivList = "1ms,2ms",
        VoltsDivList = "1V,2V",
    };

    private static (TabOscilloscope Tab, IBaselineScope Scope, List<CaptureBeep> Beeps) Connected(IScopeClient client, string model = "DS2000A")
    {
        var tab = new TabOscilloscope();
        var beeps = new List<CaptureBeep>();
        tab.VendorComboBox.SelectedItem = "Rigol";
        tab.SeriesOrModelComboBox.SelectedItem = model;
        tab.HostTextBox.Text = "192.0.2.10";
        tab.PortTextBox.Text = "5555";
        Dispatcher.UIThread.RunJobs();
        tab.UseConnectedClientForTests(client);
        tab.UseAdministrator(true);
        tab.BeepOverrideForTests = beeps.Add;
        return (tab, tab, beeps);
    }

    // Owner decision, 2026-12-02: the administrator's alone, and only for a model whose values CRT can read.
    [Fact]
    public void Deep_capture_is_offered_to_the_administrator_for_a_model_CRT_can_read()
    {
        UiTest.Run(() =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(new SimulatedRigol());

            Assert.Equal(1_400_000, scope.DeepCapture!.PinDepth);
            Assert.Equal("DS2000A", scope.Model!.SeriesOrModel);

            tab.UseAdministrator(false);
            Assert.Null(scope.DeepCapture);

            Assert.Null(Connected(new SimulatedRigol(), "DS1000Z").Scope.DeepCapture);
        });
    }

    // ###########################################################################################
    // The live screen: its points and settings, read on the session - the settings asked again only when asked for - with
    // nothing in the communication log, and the waveform reader put back as it was found.
    // ###########################################################################################
    [Fact]
    public async Task The_live_screen_is_read_and_the_waveform_reader_put_back()
    {
        var rigol = new SimulatedRigol { State = { [":WAVeform:FORMat?"] = "ASC" } };

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);
            tab.StartRecordingOutputLinesForTests();

            LiveReading reading = (await scope.ReadLiveAsync(true, false, CancellationToken.None))!;
            VirtualScopeFrame first = reading.Frame;
            Assert.Empty(reading.TriggerStatus);
            Assert.Equal(1400, first.Channels[0].Codes.Length);
            Assert.Equal(5e-6, first.Settings.SecondsPerDivision, 12);
            Assert.Equal("BYTE", rigol.State[":WAVeform:FORMat?"]);

            rigol.Sent.Clear();
            Assert.NotNull(await scope.ReadLiveAsync(false, false, CancellationToken.None));
            Assert.Equal([":WAVeform:DATA?"], rigol.Sent);

            // An automatic run asks the trigger's status with it.
            rigol.Sent.Clear();
            Assert.Equal("TD", (await scope.ReadLiveAsync(false, true, CancellationToken.None))!.TriggerStatus);
            Assert.Equal([":WAVeform:DATA?", ":TRIGger:STATus?"], rigol.Sent);

            await scope.EndLiveAsync();
            Assert.Equal("ASC", rigol.State[":WAVeform:FORMat?"]);
            Assert.DoesNotContain(tab.RecordedOutputLinesForTests, line => line.Contains("SCPI", StringComparison.Ordinal));

            // Ended, and asked again: set up again.
            rigol.Sent.Clear();
            Assert.NotNull(await scope.ReadLiveAsync(true, false, CancellationToken.None));
            Assert.Contains(":WAVeform:MODE NORMal", rigol.Sent);
        });
    }

    // ###########################################################################################
    // A deep capture of the depth a pin is captured at, its steps told and its two sounds made - and the oscilloscope as it was
    // found: running, its depth, its read range.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_reads_the_pins_depth_with_its_two_sounds_and_puts_the_oscilloscope_back()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, List<CaptureBeep> beeps) = Connected(rigol);
            var steps = new List<DeepCaptureStage>();
            string depth = rigol.State[":ACQuire:MDEPth?"];

            DeepCaptureResult result = await scope.CaptureDeepAsync(step => steps.Add(step.Stage), CancellationToken.None);

            Assert.Null(result.Problem);
            Assert.Equal(1_400_000, result.Trace!.Count);
            Assert.Equal(
                [DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full, DeepCaptureStage.Reading],
                steps.Distinct());
            Assert.Equal([CaptureBeep.Started, CaptureBeep.Done], beeps);
            Assert.True(rigol.Running);
            Assert.Equal((depth, "1400"), (rigol.State[":ACQuire:MDEPth?"], rigol.State[":WAVeform:STOP?"]));
        });
    }

    // ###########################################################################################
    // A steady pin that never triggers (owner decision, 2026-12-01): its screen is kept, nothing armed, the depth left alone - and a
    // scope waiting for its trigger, whose screen is an old one, is captured as ever. So is a PULSING pin whose signal only does
    // not reach the trigger level: kept as its screen, a 1 MHz signal was 1,400 points at 10 MSa/s (measured 2026-12-02).
    // ###########################################################################################
    [Theory]
    [InlineData("AUTO", true, 1_400, false)]
    [InlineData("AUTO", false, 1_400_000, true)]
    [InlineData("WAIT", true, 1_400_000, true)]
    public async Task A_steady_pin_that_never_triggers_keeps_the_screen(string status, bool steady, int points, bool armed)
    {
        var rigol = new SimulatedRigol { IdleStatus = status, ScreenIsSteady = steady };

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, List<CaptureBeep> beeps) = Connected(rigol);
            var steps = new List<DeepCaptureStage>();

            DeepCaptureResult result = await scope.CaptureDeepAsync(step => steps.Add(step.Stage), CancellationToken.None);

            Assert.Equal(points, result.Trace!.Count);
            Assert.Equal(14, result.Trace.ScreenDivisions);
            Assert.Equal(armed, rigol.Sent.Contains(":SINGle"));
            Assert.Equal(!armed, steps.Contains(DeepCaptureStage.Steady));
            Assert.Equal([CaptureBeep.Started, CaptureBeep.Done], beeps);
        });
    }

    [Fact]
    public async Task Channel_1_switched_off_is_said_and_the_session_stays()
    {
        var rigol = new SimulatedRigol { State = { [":CHANnel1:DISPlay?"] = "0" } };

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, List<CaptureBeep> beeps) = Connected(rigol);

            DeepCaptureResult result = await scope.CaptureDeepAsync(_ => { }, CancellationToken.None);

            Assert.Equal((null, VirtualScopeWording.ChannelOff), (result.Trace, result.Problem));
            Assert.Empty(beeps);
            Assert.DoesNotContain(":SINGle", rigol.Sent);
            Assert.True(tab.IsSessionEstablishedForTests);
        });
    }

    // Called off while it waits: neither a capture nor a problem, and the oscilloscope running again.
    [Fact]
    public async Task A_deep_capture_called_off_says_nothing_and_leaves_the_session_and_the_oscilloscope_as_they_were()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);
            using var cancel = new CancellationTokenSource();

            DeepCaptureResult result = await scope.CaptureDeepAsync(
                step =>
                {
                    if (step.Stage == DeepCaptureStage.Waiting)
                    {
                        cancel.Cancel();
                    }
                },
                cancel.Token);

            Assert.Equal((null, null), (result.Trace, result.Problem));
            Assert.True(rigol.Running);
            Assert.True(tab.IsSessionEstablishedForTests);
        });
    }

    // A scope that stops answering ends the session, as any command's failure does - and the reading says nothing but that there
    // is none.
    [Fact]
    public async Task A_reading_that_fails_ends_the_session()
    {
        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(new DeadScope());

            Assert.Null(await scope.ReadLiveAsync(true, false, CancellationToken.None));
            Assert.False(tab.IsSessionEstablishedForTests);

            DeepCaptureResult result = await scope.CaptureDeepAsync(_ => { }, CancellationToken.None);
            Assert.Null(result.Trace);
            Assert.Equal(VirtualScopeWording.DeepNoSession, result.Problem);
        });
    }

    private sealed class DeadScope : IScopeClient
    {
        public Task SendAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");
    }
}
