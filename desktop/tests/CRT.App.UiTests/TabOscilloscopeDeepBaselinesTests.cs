using Avalonia.Controls;
using Avalonia.Interactivity;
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
        deep.FastestSampleRate = "2GSa/s";
        deep.PointsPerRead = "250k";
        deep = RigolDsCommands.Filled(deep);

        // The same with no "Force trigger" - a command a model may lack.
        MainDocument.OscilloscopeRow noForce = Model(NoForceTrigger);
        noForce.WaveformReading = deep.WaveformReading;
        noForce.MemoryDepths = deep.MemoryDepths;
        noForce.FastestSampleRate = deep.FastestSampleRate;
        noForce.PointsPerRead = deep.PointsPerRead;
        noForce = RigolDsCommands.Filled(noForce);
        noForce.ForceTrigger = string.Empty;

        string main = MainFiles.Write(
            this.thisWorkspace.Root,
            [new MainFiles.Board("Commodore/C64/250407", "C64", "250407")],
            [deep, Model("DS1000Z"), noForce, SimulatedRohdeSchwarzMxo.Model, SimulatedSiglent.Model]);

        DataManager.LoadFrom(this.thisWorkspace.Root, main, this.thisWorkspace.Path_("own-oscilloscopes.json"));

        // "Test deep capture" passed on it as it is - what offers a deep capture, with what it measured (2026-12-05).
        UserSettings.SetDeepCaptureTestPassed("Rigol", "DS2000A", DeepCaptureTestPass.Of(deep, Measured, DateTime.UtcNow));
        UserSettings.SetDeepCaptureTestPassed("Rigol", NoForceTrigger, DeepCaptureTestPass.Of(noForce, Measured, DateTime.UtcNow));

        foreach (MainDocument.OscilloscopeRow other in new[] { SimulatedRohdeSchwarzMxo.Model, SimulatedSiglent.Model })
        {
            UserSettings.SetDeepCaptureTestPassed(
                other.Brand, other.SeriesOrModel, DeepCaptureTestPass.Of(other, new DeepCaptureMeasured(10, 5_000_000), DateTime.UtcNow));
        }
    }

    private const string NoForceTrigger = "DS2000A no force";

    // What "Test deep capture" measured on the owner's DS2202A.
    private static readonly DeepCaptureMeasured Measured = new(14, 200_000);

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
        OperationComplete = "*OPC?",
        DrainErrorQueue = ":SYSTem:ERRor?",
        SetTimeDiv = ":TIMebase:SCALe {0}",
        SetVoltsDiv = ":CHANnel1:SCALe {0}",
        SetTriggerLevel = ":TRIGger:EDGe:LEVel {0}",
    };

    private static (TabOscilloscope Tab, IBaselineScope Scope, List<CaptureBeep> Beeps) Connected(
        IScopeClient client, string model = "DS2000A", bool autoConnect = false, string vendor = "Rigol")
    {
        var tab = new TabOscilloscope();
        var beeps = new List<CaptureBeep>();
        tab.VendorComboBox.SelectedItem = vendor;
        tab.SeriesOrModelComboBox.SelectedItem = model;
        tab.HostTextBox.Text = "192.0.2.10";
        tab.PortTextBox.Text = "5555";
        Dispatcher.UIThread.RunJobs();
        tab.UseConnectedClientForTests(client, autoConnect);
        tab.BeepOverrideForTests = beeps.Add;
        return (tab, tab, beeps);
    }

    // For everybody since 2026-12-03 - and only for a model whose values CRT can read, with what the test measured.
    [Fact]
    public void Deep_capture_is_offered_for_a_model_CRT_can_read()
    {
        UiTest.Run(() =>
        {
            (_, IBaselineScope scope, _) = Connected(new SimulatedRigol());

            Assert.Equal(1_400_000, scope.DeepCapture!.PinDepth);
            Assert.Equal((14, 200_000d), (scope.DeepCapture.ScreenDivisions, scope.DeepCapture.ReadBytesPerSecond));
            Assert.Equal("DS2000A", scope.Model!.SeriesOrModel);

            Assert.Null(Connected(new SimulatedRigol(), "DS1000Z").Scope.DeepCapture);
        });
    }

    // ###########################################################################################
    // ONLY ONCE "Test deep capture" PASSED ON THE MODEL AS IT IS (owner request, 2026-12-05: "the speed value from the test, that
    // should be mandatory to pass, before "Deep capture" can be run"): with no pass kept, or one of other values - a box changed,
    // the published model updated - none is offered; a model renamed keeps its pass.
    // ###########################################################################################
    [Fact]
    public void Deep_capture_is_offered_only_once_the_test_passed_on_the_model_as_it_is()
    {
        UiTest.Run(() =>
        {
            OscilloscopeEntry model = DataManager.Oscilloscopes.Single(entry => entry.SeriesOrModel == "DS2000A");
            Assert.Equal(Measured, TabOscilloscope.MeasuredOn(model));

            MainDocument.OscilloscopeRow changed = OscilloscopeModelRules.With(model.Row!, copy => copy.PointsPerRead = "125k");
            Assert.Null(TabOscilloscope.MeasuredOn(OscilloscopeEntry.From(changed)));

            UserSettings.MoveDeepCaptureTestPassed("Rigol", "DS2000A", "Rigol", "DS2000A plus");
            Assert.Null(Connected(new SimulatedRigol()).Scope.DeepCapture);
            MainDocument.OscilloscopeRow renamed = OscilloscopeModelRules.With(model.Row!, copy => copy.SeriesOrModel = "DS2000A plus");
            Assert.Equal(Measured, TabOscilloscope.MeasuredOn(OscilloscopeEntry.From(renamed)));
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
    // A deep capture of the depth a pin is captured at, its steps told - and the oscilloscope as it was found: running, its depth, its
    // read range. The sounds are the window's.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_reads_the_pins_depth_and_puts_the_oscilloscope_back()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, List<CaptureBeep> beeps) = Connected(rigol);
            var steps = new List<DeepCaptureStage>();
            string depth = rigol.State[":ACQuire:MDEPth?"];

            DeepCaptureResult result = await scope.CaptureDeepAsync(step => steps.Add(step.Stage), null, CancellationToken.None);

            Assert.Null(result.Problem);
            Assert.Equal(1_400_000, result.Trace!.Count);
            Assert.Equal(
                [DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full, DeepCaptureStage.Reading],
                steps.Distinct());
            Assert.Empty(beeps);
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
            (_, IBaselineScope scope, _) = Connected(rigol);
            var steps = new List<DeepCaptureStage>();

            DeepCaptureResult result = await scope.CaptureDeepAsync(step => steps.Add(step.Stage), null, CancellationToken.None);

            Assert.Equal(points, result.Trace!.Count);
            Assert.Equal(14, result.Trace.ScreenDivisions);
            Assert.Equal(armed, rigol.Sent.Contains(":SINGle"));
            Assert.Equal(!armed, steps.Contains(DeepCaptureStage.Steady));
        });
    }

    // ###########################################################################################
    // An automatic run's captures: the settings read a moment ago are not read again, the depth stays the pin's between two, and
    // the run's end puts back what the first found - its depth, running.
    // ###########################################################################################
    [Fact]
    public async Task A_runs_captures_keep_the_depth_until_the_run_ends()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, _) = Connected(rigol);
            VirtualScopeSettings known = (await scope.ReadLiveAsync(true, true, CancellationToken.None))!.Frame.Settings;
            rigol.Sent.Clear();

            DeepCaptureResult first = await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => true), CancellationToken.None);

            Assert.Equal((1_400_000, null, false), (first.Trace!.Count, first.Problem, first.HasSlipped));
            Assert.Equal(known, first.Trace.Settings);
            Assert.DoesNotContain(":TIMebase:SCALe?", rigol.Sent);

            // Asked of it next, it is back on its live screen.
            Assert.Equal(1400, (await scope.ReadLiveAsync(false, true, CancellationToken.None))!.Frame.Channels[0].Codes.Length);
            Assert.True(rigol.Running);
            Assert.Equal(("1400000", "1", "1400"), (rigol.State[":ACQuire:MDEPth?"], rigol.State[":WAVeform:STARt?"], rigol.State[":WAVeform:STOP?"]));

            DeepCaptureResult slipped = await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => false), CancellationToken.None);
            Assert.Equal((null, null, true), (slipped.Trace, slipped.Problem, slipped.HasSlipped));

            await scope.EndDeepRunAsync();
            Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);
            Assert.True(rigol.Running);

            // Over, there is nothing more to put back.
            rigol.Sent.Clear();
            await scope.EndDeepRunAsync();
            Assert.Empty(rigol.Sent);
        });
    }

    // ###########################################################################################
    // *** PUT BACK WHATEVER THE MODEL NOW SAYS (code review, 2026-12-07). *** The run's end asked whether a deep capture is still
    // offered and put nothing back when not - a value of the model changed in "Edit my model" during the run, so that "Test deep
    // capture" no longer counts, left the oscilloscope at the run's depth of 1.4M, its screen ghosting, and the run forgotten.
    // ###########################################################################################
    [Fact]
    public async Task A_run_ends_putting_the_oscilloscope_back_though_a_deep_capture_is_no_longer_offered()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);
            VirtualScopeSettings known = (await scope.ReadLiveAsync(true, true, CancellationToken.None))!.Frame.Settings;
            Assert.NotNull((await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => true), CancellationToken.None)).Trace);
            await scope.ReadLiveAsync(false, true, CancellationToken.None);
            Assert.Equal("1400000", rigol.State[":ACQuire:MDEPth?"]);

            // The pass no longer for the model as it is.
            UserSettings.MoveDeepCaptureTestPassed("Rigol", "DS2000A", "Rigol", "DS2000A plus");
            Assert.Null(scope.DeepCapture);

            await scope.EndDeepRunAsync();

            Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);
            Assert.True(rigol.Running);
            Assert.False(tab.HoldsDeepRun);
        });
    }

    // ###########################################################################################
    // *** A SINGLE DEEP CAPTURE UNDER WAY AS CRT GOES IS CALLED OFF AND THE OSCILLOSCOPE PUT BACK FIRST (code review, 2026-12-07). ***
    // A capture outside a round sets the memory depth and stops the oscilloscope, and puts it back only in its own finally - and
    // HoldsDeepRun knew only a round: quitting or an update's restart in the middle of its eight seconds waited for nothing, and the
    // DS2202A was left at 1.4M and stopped. Caught reading the memory, it is called off at its next exchange and waited for.
    // ###########################################################################################
    [Fact]
    public async Task A_single_deep_capture_under_way_as_CRT_goes_is_called_off_and_the_oscilloscope_put_back_first()
    {
        var rigol = new SimulatedRigol();
        var held = new HeldAtTheMemory(rigol);

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(held);
            Task<DeepCaptureResult> capturing = scope.CaptureDeepAsync(_ => { }, null, CancellationToken.None);

            try
            {
                await held.Reached;
                Assert.Equal("1400000", rigol.State[":ACQuire:MDEPth?"]);
                Assert.False(rigol.Running);
                Assert.True(tab.HoldsDeepRun);

                Task puttingBack = tab.PutBackDeepRunAsync();
                Assert.False(puttingBack.IsCompleted);

                held.LetGo();
                await puttingBack;

                Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);
                Assert.True(rigol.Running);
                Assert.False(tab.HoldsDeepRun);
                Assert.Equal((null, null), ((await capturing).Trace, (await capturing).Problem));
            }
            finally
            {
                held.LetGo();
                await capturing;
            }

            // CRT staying after all - an update's restart that failed - captures again.
            Assert.NotNull((await scope.CaptureDeepAsync(_ => { }, null, CancellationToken.None)).Trace);
        });
    }

    // ###########################################################################################
    // *** AND SO IS "TEST DEEP CAPTURE" (code review, 2026-12-07). *** Its capture sets the depth and stops the oscilloscope as a single
    // capture's does: caught reading the memory as CRT goes, it is called off and waited for, the oscilloscope as it was found.
    // ###########################################################################################
    [Fact]
    public async Task Test_deep_capture_under_way_as_CRT_goes_is_called_off_and_the_oscilloscope_put_back_first()
    {
        var rigol = new SimulatedRigol();
        var held = new HeldAtTheMemory(rigol);

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, _, _) = Connected(held);
            tab.TestDeepCaptureButton.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

            try
            {
                await held.Reached;
                Assert.False(rigol.Running);
                Assert.True(tab.HoldsDeepRun);

                Task puttingBack = tab.PutBackDeepRunAsync();
                Assert.False(puttingBack.IsCompleted);

                held.LetGo();
                await puttingBack;

                Assert.True(tab.DeepTestRunForTests.IsCompleted);
                Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);
                Assert.True(rigol.Running);
                Assert.False(tab.HoldsDeepRun);
            }
            finally
            {
                held.LetGo();
                await tab.DeepTestRunForTests;
            }
        });
    }

    // The simulated DS2202A, its first read of the deep memory held until let go - a capture caught in the middle of it.
    private sealed class HeldAtTheMemory(SimulatedRigol rigol) : IScopeClient
    {
        private readonly TaskCompletionSource thisReached = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource thisLetGo = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public Task Reached => this.thisReached.Task;

        public void LetGo() => this.thisLetGo.TrySetResult();

        public Task SendAsync(string commandText, CancellationToken cancellationToken) => rigol.SendAsync(commandText, cancellationToken);

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => rigol.QueryLineAsync(commandText, cancellationToken);

        public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            if (rigol.State[":WAVeform:MODE?"].StartsWith("RAW", StringComparison.OrdinalIgnoreCase) && this.thisReached.TrySetResult())
            {
                await this.thisLetGo.Task;
            }

            return await rigol.QueryBinaryBlockAsync(commandText, cancellationToken);
        }
    }

    // ###########################################################################################
    // *** A TRIGGER PICKED WITH ITS LEVEL IS WHAT THE NEXT STEP OF THE LEVEL GOES FROM (code review, 2026-12-07). *** The keys step the
    // edge's trigger level from the level last sent or read (TabOscilloscope.Keyboard.cs); a trigger picked in the virtual oscilloscope
    // sends a level too - an edge's its own, a pulse's the pulse's - and changed nothing of what the steps went from: after a pulse's
    // level was moved and "Rising" picked with it, the next Up stepped from the old level and the trigger jumped back.
    // ###########################################################################################
    [Fact]
    public async Task A_trigger_picked_with_its_level_is_what_the_next_step_of_the_level_goes_from()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);
            tab.SetLastTriggerLevelVoltsForTests(0.5);

            scope.SetTrigger(TriggerEdges.Rising, null, 1.5);
            await tab.TriggerSettingForTests;

            Assert.Equal("1.5", rigol.State[":TRIGger:EDGe:LEVel?"]);
            Assert.Equal(1.5, tab.LastTriggerLevelVoltsForTests);

            // A pulse's level is its own, and the edge's is read from the oscilloscope at the next step.
            scope.SetTrigger(TriggerEdges.Rising, new PulseTrigger(true, true, 1e-6), 2);
            await tab.TriggerSettingForTests;

            Assert.Null(tab.LastTriggerLevelVoltsForTests);
        });
    }

    // ###########################################################################################
    // A session just opened is one at once, as the window's title says it is - not only once its first ping is answered (owner report,
    // 2026-12-02: "It now states the scope is not connected, though the window title clearly shows it is connected").
    // ###########################################################################################
    [Fact]
    public async Task A_session_just_opened_is_read_at_once()
    {
        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(new SimulatedRigol());

            Assert.True(tab.IsSessionEstablishedForTests);
            Assert.NotNull(await scope.ReadLiveAsync(true, true, CancellationToken.None));
        });
    }

    // ###########################################################################################
    // The 0 V position: the oscilloscope's own channel offset by half a volt, the steps asked for while one is on its way gathered into the
    // next.
    // ###########################################################################################
    [Fact]
    public async Task The_zero_position_is_the_oscilloscopes_own()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);

            // 1 V a division, 0 V three divisions under the middle.
            for (int i = 0; i < 5; i++)
            {
                scope.StepZero(1);
            }

            await tab.ZeroMovingForTests;
            Assert.Equal("-0.5", rigol.State[":CHANnel1:OFFSet?"]);
            Assert.InRange(rigol.Sent.Count(command => command.StartsWith(":CHANnel1:OFFSet ", StringComparison.Ordinal)), 1, 5);

            scope.StepZero(-2);
            await tab.ZeroMovingForTests;
            Assert.Equal("-1.5", rigol.State[":CHANnel1:OFFSet?"]);

            // Set as a run starts - a step asked for after it goes from there.
            scope.StepZero(3);
            scope.SetZero(-3);
            scope.StepZero(1);
            await tab.ZeroMovingForTests;
            Assert.Equal("-2.5", rigol.State[":CHANnel1:OFFSet?"]);
        });
    }

    // ###########################################################################################
    // The session dropped and opened again in the middle of a run: what the run found at first is kept - its depth goes back to that
    // as it ends, not to the run's own - and the depth is set on the new session, as the oscilloscope may have been switched off.
    // ###########################################################################################
    [Fact]
    public async Task A_session_opened_again_in_a_run_keeps_what_the_run_found()
    {
        var rigol = new SimulatedRigol();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(rigol);
            VirtualScopeSettings known = (await scope.ReadLiveAsync(true, true, CancellationToken.None))!.Frame.Settings;
            Assert.NotNull((await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => true), CancellationToken.None)).Trace);
            await scope.ReadLiveAsync(false, true, CancellationToken.None);

            // Another session, the oscilloscope switched off and on: at a depth of its own.
            rigol.State[":ACQuire:MDEPth?"] = "14000";
            tab.UseConnectedClientForTests(new AnotherSession(rigol));
            Assert.NotNull((await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => true), CancellationToken.None)).Trace);
            await scope.ReadLiveAsync(false, true, CancellationToken.None);
            Assert.Equal("1400000", rigol.State[":ACQuire:MDEPth?"]);

            await scope.EndDeepRunAsync();
            Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);
        });
    }

    // ###########################################################################################
    // *** THE LIVE SCREEN TOO PUTS BACK WHAT IT FOUND AT FIRST (code review, 2026-12-20). *** A MXO 4 has its record kept short while its
    // screen is read. The session dropped and opened again, the second one found CRT's own 10,000 points and put those back: the
    // scope was left at them, out of its automatic depth. Ended, what is found next is the next one's own.
    // ###########################################################################################
    [Fact]
    public async Task A_session_opened_again_puts_back_what_the_live_screen_found_at_first()
    {
        var mxo = new SimulatedRohdeSchwarzMxo();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(
                mxo, SimulatedRohdeSchwarzMxo.Model.SeriesOrModel, vendor: SimulatedRohdeSchwarzMxo.Model.Brand);
            string format = mxo.State["FORMat:DATA?"];
            Assert.Equal("AUTO", mxo.State["ACQuire:POINts:MODE?"]);

            Assert.NotNull(await scope.ReadLiveAsync(true, false, CancellationToken.None));
            Assert.NotEqual("AUTO", mxo.State["ACQuire:POINts:MODE?"]);

            tab.UseConnectedClientForTests(new AnotherSession(mxo));
            Assert.NotNull(await scope.ReadLiveAsync(true, false, CancellationToken.None));

            await scope.EndLiveAsync();
            Assert.Equal(("AUTO", format), (mxo.State["ACQuire:POINts:MODE?"], mxo.State["FORMat:DATA?"]));

            // Put back, there is nothing more to - and the next live screen goes by what it finds itself.
            mxo.Sent.Clear();
            await scope.EndLiveAsync();
            Assert.Empty(mxo.Sent);

            await mxo.SendAsync("ACQuire:POINts:MODE MANual", CancellationToken.None);
            await mxo.SendAsync("ACQuire:POINts 50000", CancellationToken.None);
            string set = mxo.State["ACQuire:POINts?"];
            Assert.NotNull(await scope.ReadLiveAsync(true, false, CancellationToken.None));
            Assert.NotEqual(set, mxo.State["ACQuire:POINts?"]);
            await scope.EndLiveAsync();
            Assert.Equal(set, mxo.State["ACQuire:POINts?"]);
        });
    }

    // Dropped and opened again with the live screen not read on it since, it is put back on the session there is.
    [Fact]
    public async Task What_the_live_screen_found_goes_back_on_a_session_it_was_not_read_on()
    {
        var mxo = new SimulatedRohdeSchwarzMxo();

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(
                mxo, SimulatedRohdeSchwarzMxo.Model.SeriesOrModel, vendor: SimulatedRohdeSchwarzMxo.Model.Brand);

            Assert.NotNull(await scope.ReadLiveAsync(true, false, CancellationToken.None));
            tab.UseConnectedClientForTests(new AnotherSession(mxo));
            await scope.EndLiveAsync();

            Assert.Equal("AUTO", mxo.State["ACQuire:POINts:MODE?"]);
        });
    }

    // ###########################################################################################
    // *** A SIGLENT'S LIVE SCREEN IS ITS RECORD THINNED - AND A ROUND'S CAPTURE CHANGES THE RECORD (code review, 2026-12-20). *** At 1 ms a
    // division its 20M record thinned is a screen of some 1,400 points; behind a capture of 2M the same thinning gave 140, drawn by the
    // old scale as a tenth of the screen until the settings were read again, some four seconds on. Every screen is the whole one at
    // once: after a capture, the next one and the round's end - where a scope found at 20k is back to 1,334 points a screen.
    // ###########################################################################################
    [Theory]
    [InlineData("20M")]
    [InlineData("20k")]
    public async Task The_live_screen_of_a_thinned_record_is_whole_right_after_a_rounds_capture(string depth)
    {
        var siglent = new SimulatedSiglent();
        siglent.State[":TIMebase:SCALe?"] = "1.00E-03";
        siglent.State[":ACQuire:MDEPth?"] = depth;

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, _) = Connected(siglent, SimulatedSiglent.Model.SeriesOrModel, vendor: SimulatedSiglent.Model.Brand);
            VirtualScopeSettings known = (await scope.ReadLiveAsync(true, true, CancellationToken.None))!.Frame.Settings;
            await AssertWholeScreenAsync();

            for (int pin = 0; pin < 2; pin++)
            {
                DeepCaptureResult captured = await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(known, _ => true), CancellationToken.None);
                Assert.Equal((2_000_000, null), (captured.Trace!.Count, captured.Problem));
                await AssertWholeScreenAsync();
            }

            await scope.EndDeepRunAsync();
            Assert.Equal(depth, siglent.State[":ACQuire:MDEPth?"]);
            await AssertWholeScreenAsync();

            async Task AssertWholeScreenAsync()
            {
                VirtualScopeChannel channel = (await scope.ReadLiveAsync(false, true, CancellationToken.None))!.Frame.Channels[0];

                Assert.InRange(channel.Codes.Length, 1_300, 1_400);
                Assert.InRange(channel.Codes.Length * channel.Settings.Preamble.XIncrement, 0.99e-2, 1.01e-2);
            }
        });
    }

    private sealed class AnotherSession(IScopeClient scope) : IScopeClient
    {
        public Task SendAsync(string commandText, CancellationToken cancellationToken) => scope.SendAsync(commandText, cancellationToken);

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => scope.QueryLineAsync(commandText, cancellationToken);

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => scope.QueryBinaryBlockAsync(commandText, cancellationToken);
    }

    // ###########################################################################################
    // *** A ROUND THAT CAPTURES EVERY PIN FROM ITS MEMORY STILL KEEPS A STEADY PIN'S SCREEN ON A MODEL WITH NO "Force trigger" (code
    // review, 2026-12-11). *** Nothing else ends the wait of a pin that never triggers: the round stood still on a ground pin until
    // "Cancel capture". A model with it arms and forces, as the round asks.
    // ###########################################################################################
    [Theory]
    [InlineData("DS2000A", 1_400_000, true)]
    [InlineData(NoForceTrigger, 1_400, false)]
    public async Task A_rounds_steady_pin_is_captured_from_memory_only_where_a_trigger_can_be_forced(string model, int points, bool armed)
    {
        var rigol = new SimulatedRigol { IdleStatus = "AUTO", ScreenIsSteady = true };

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, _) = Connected(rigol, model);
            Assert.NotNull(scope.DeepCapture);

            DeepCaptureResult result = await scope.CaptureDeepAsync(
                _ => { }, new DeepCaptureInRun(null, _ => true, KeepsSteadyScreen: false), CancellationToken.None);

            Assert.Equal(points, result.Trace!.Count);
            Assert.Equal(armed, rigol.Sent.Contains(":SINGle"));
            await scope.EndDeepRunAsync();
        });
    }

    // A steady pin's screen is asked about too: the probe slipped off it, the air's screen is not kept.
    [Fact]
    public async Task A_steady_screen_the_probe_slipped_off_is_not_kept()
    {
        var rigol = new SimulatedRigol { IdleStatus = "AUTO", ScreenIsSteady = true };

        await UiTest.RunAsync(async () =>
        {
            (_, IBaselineScope scope, _) = Connected(rigol);

            DeepCaptureResult slipped = await scope.CaptureDeepAsync(_ => { }, new DeepCaptureInRun(null, _ => false), CancellationToken.None);

            Assert.Equal((null, null, true), (slipped.Trace, slipped.Problem, slipped.HasSlipped));
            Assert.DoesNotContain(":SINGle", rigol.Sent);
        });
    }

    [Fact]
    public async Task Channel_1_switched_off_is_said_and_the_session_stays()
    {
        var rigol = new SimulatedRigol { State = { [":CHANnel1:DISPlay?"] = "0" } };

        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, List<CaptureBeep> beeps) = Connected(rigol);

            DeepCaptureResult result = await scope.CaptureDeepAsync(_ => { }, null, CancellationToken.None);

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
                null,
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

            DeepCaptureResult result = await scope.CaptureDeepAsync(_ => { }, null, CancellationToken.None);
            Assert.Null(result.Trace);
            Assert.Equal(VirtualScopeWording.DeepNoSession, result.Problem);

            // A run's end with no session says nothing.
            await scope.EndDeepRunAsync();
        });
    }

    // ###########################################################################################
    // A READING LEFT UNANSWERED ENDS THE SESSION, AND AUTOMATIC CONNECTING BRINGS IT BACK (owner report, 2026-12-04: "the scope
    // is not available, though I think it did show as available when launching the application ... All I then did was to click
    // the "Connect to oscilloscope" and it then connected"): the first live reading after minutes with nothing sent went
    // unanswered, and its failure held automatic connecting back - saying so of the Identify command, which nothing had sent.
    // Only "Try it" holds it: connecting would send the very command it tried again and again. The output names the command.
    // ###########################################################################################
    [Fact]
    public async Task A_reading_left_unanswered_holds_no_automatic_connect_and_names_its_command()
    {
        await UiTest.RunAsync(async () =>
        {
            (TabOscilloscope tab, IBaselineScope scope, _) = Connected(new UnansweringScope(), autoConnect: true);
            tab.StartRecordingOutputLinesForTests();

            Assert.Null(await scope.ReadLiveAsync(true, false, CancellationToken.None));

            Assert.False(tab.IsSessionEstablishedForTests);
            Assert.False(tab.IsAutomaticConnectHeldForTests);
            Assert.DoesNotContain(
                tab.RecordedOutputLinesForTests, line => line.Contains(TabOscilloscope.AutomaticConnectHeldLine, StringComparison.Ordinal));
            Assert.Contains(
                tab.RecordedOutputLinesForTests,
                line => line.Contains(
                    ScopeFailureWording.WithLastSent(VirtualScopeWording.NoAnswerInTime, ":WAVeform:SOURce?"), StringComparison.Ordinal));
        });
    }

    // Takes a command and lets the wait for its answer run out - at once, as the five seconds would.
    private sealed class UnansweringScope : IScopeClient
    {
        public string LastSent { get; private set; } = string.Empty;

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.LastSent = commandText;
            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.LastSent = commandText;
            throw new OperationCanceledException();
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.LastSent = commandText;
            throw new OperationCanceledException();
        }
    }

    private sealed class DeadScope : IScopeClient
    {
        public Task SendAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => throw new IOException("gone");
    }
}
