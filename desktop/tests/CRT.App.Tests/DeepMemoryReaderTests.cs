using System.Globalization;
using System.Text;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// One "Deep memory" capture (DeepMemoryReader) against a fake DS2202A that answers from a script and keeps a memory of
// 600,000 points - its commands as the DS2000 programming guide reads the internal memory, and the oscilloscope ALWAYS put
// back as it was found: done, called off or failed.
public sealed class DeepMemoryReaderTests
{
    // 600,000 points 0.1 us apart from -30 ms: the trigger is point 300,000 (from 0).
    private const string Memory = "0,2,600000,1,1e-07,-3e-02,0,4e-02,-76,127";

    private static readonly WaveformPreamble Screen = WaveformPreamble.TryParse("0,0,1400,1,5e-08,-3.5e-05,0,4e-02,-76,127")!;
    private static readonly VirtualScopeChannelSettings Channel = new(1, 1, -3, "DC", Screen);
    // A trigger level the signal never reaches: the captures' 0 s stays the memory's own (DeepTrigger).
    private static readonly VirtualScopeSettings Settings = new(5e-6, 0, 2e9, "EDGE", "CHAN1", 75, "POS", "AUTO", [Channel]);

    private sealed class FakeDeepRigol : IScopeClient
    {
        private long thisStart = 1;
        private long thisStop = 1;

        public FakeDeepRigol(params string[] statusesAfterSingle)
        {
            this.Statuses = new Queue<string>(statusesAfterSingle);
            this.Codes = new byte[600_000];
            for (int i = 0; i < this.Codes.Length; i++)
            {
                this.Codes[i] = (byte)(i % 251);
            }
        }

        public Dictionary<string, string> Answers { get; } = new()
        {
            [":ACQuire:MDEPth?"] = "14000",
            [":TRIGger:SWEep?"] = "AUTO",
            [":WAVeform:SOURce?"] = "CHAN1",
            [":WAVeform:MODE?"] = "NORM",
            [":WAVeform:FORMat?"] = "BYTE",
            [":WAVeform:STARt?"] = "1",
            [":WAVeform:STOP?"] = "1400",
            [":WAVeform:PREamble?"] = Memory,
        };

        public string StatusBefore { get; set; } = "AUTO";

        public Queue<string> Statuses { get; }

        public byte[] Codes { get; }

        public List<string> Sent { get; } = new();

        // Asked for its scale this many times, the memory says it holds nothing.
        public int EmptyFor { get; set; }

        // A block cut short, to see the capture fail and still put the scope back.
        public long? CutBlockAt { get; set; }

        // The first change back to the screen's mode puts the read range back to the memory's last block, as a scope that
        // keeps a range per mode would - so the put-back must set it again, in RAW.
        public bool FirstModeChangeTakesTheRangeBack { get; set; }

        private bool thisSingle;
        private bool thisForced;
        private bool? thisRunning;

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            if (commandText == ":SINGle")
            {
                this.thisSingle = true;
                this.thisRunning = null;
            }

            this.thisForced |= commandText == ":TFORce";
            if (commandText is ":RUN" or ":STOP")
            {
                this.thisSingle = false;
                this.thisRunning = commandText == ":RUN";
            }
            else if (commandText.StartsWith(":WAVeform:STARt ", StringComparison.Ordinal))
            {
                this.thisStart = long.Parse(commandText[16..], CultureInfo.InvariantCulture);
            }
            else if (commandText.StartsWith(":WAVeform:STOP ", StringComparison.Ordinal))
            {
                this.thisStop = long.Parse(commandText[15..], CultureInfo.InvariantCulture);
            }

            // A setting is answered as it was set from then on - the put-back reads each back.
            int space = commandText.IndexOf(' ', StringComparison.Ordinal);
            if (space > 0)
            {
                this.Answers[commandText[..space] + "?"] = commandText[(space + 1)..];
            }

            if (commandText == ":WAVeform:MODE NORM" && this.FirstModeChangeTakesTheRangeBack && this.Sent.Contains(":WAVeform:DATA?"))
            {
                this.FirstModeChangeTakesTheRangeBack = false;
                this.Answers[":WAVeform:STARt?"] = "500001";
                this.Answers[":WAVeform:STOP?"] = "600000";
            }

            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            if (commandText == ":TRIGger:STATus?")
            {
                return Task.FromResult(this.thisRunning is { } running ? (running ? "TD" : "STOP")
                    : !this.thisSingle ? this.StatusBefore
                    : this.thisForced ? "STOP"
                    : this.Statuses.Count > 1 ? this.Statuses.Dequeue() : this.Statuses.Peek());
            }

            if (commandText == ":WAVeform:PREamble?" && this.EmptyFor-- > 0)
            {
                return Task.FromResult("0,2,0,1,1e-07,-7e-02,0,4e-02,-76,127");
            }

            return Task.FromResult(commandText == "*OPC?" ? "1" : this.Answers[commandText]);
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            long count = this.thisStop - this.thisStart + 1;
            if (this.CutBlockAt == this.thisStart)
            {
                count /= 2;
            }

            byte[] points = this.Codes[(int)(this.thisStart - 1)..(int)(this.thisStart - 1 + count)];
            return Task.FromResult<byte[]>([.. Encoding.ASCII.GetBytes("#9" + count.ToString("D9", CultureInfo.InvariantCulture)), .. points]);
        }
    }

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.CompletedTask;
    }

    // What was sent but the queries - each put-back step is followed by "*OPC?" and a read-back (ScopePutBack).
    private static IEnumerable<string> Commands(FakeDeepRigol rigol) => rigol.Sent.Where(sent => !sent.EndsWith('?'));

    // The waveform reader as found - its read range too: left at the deep read's, the screen's read gave 0 points - and the
    // depth only once it runs: set while stopped, the DS2202A kept the capture's (both measured 2026-11-30).
    private static readonly string[] PutBack =
    [
        ":WAVeform:SOURce CHAN1", ":WAVeform:STARt 1", ":WAVeform:STOP 1400", ":WAVeform:MODE NORM", ":WAVeform:FORMat BYTE",
        ":TRIGger:SWEep AUTO", ":RUN", ":ACQuire:MDEPth 14000",
    ];

    [Fact]
    public async Task Everything_is_read_in_blocks_and_the_scope_put_back()
    {
        var rigol = new FakeDeepRigol("WAIT", "WAIT", "TD", "STOP");
        var stages = new List<DeepCaptureProgress>();

        DeepTrace trace = await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, stages.Add, CancellationToken.None);

        Assert.Equal(rigol.Codes, trace.Codes);
        Assert.Equal(600_000, trace.MemoryPoints);
        Assert.Equal(-0.03, trace.Preamble.XOrigin, 12);
        Assert.Equal(
            [DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full,
             DeepCaptureStage.Reading, DeepCaptureStage.Reading, DeepCaptureStage.Reading, DeepCaptureStage.Reading],
            stages.Select(stage => stage.Stage));
        Assert.Equal([0L, 250_000L, 500_000L, 600_000L], stages.Where(stage => stage.Stage == DeepCaptureStage.Reading).Select(stage => stage.Read));

        Assert.Equal(":ACQuire:MDEPth 1400000", rigol.Sent[8]);
        Assert.Equal(":SINGle", rigol.Sent[9]);
        Assert.Contains(":WAVeform:MODE RAW", rigol.Sent);
        Assert.Equal(3, rigol.Sent.Count(sent => sent == ":WAVeform:DATA?"));
        Assert.Equal(PutBack, Commands(rigol).TakeLast(PutBack.Length));
    }

    // The waveform reader is the one the scope had, whatever it was - its channel, mode and format, and its read range: left
    // at the deep read's last block, the DS2202A's screen reads gave 0 points and the live screen stayed empty (2026-11-30).
    [Fact]
    public async Task The_screens_read_range_is_put_back_as_it_was_found()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP");
        rigol.Answers[":WAVeform:STARt?"] = "101";
        rigol.Answers[":WAVeform:STOP?"] = "700";
        rigol.Answers[":WAVeform:SOURce?"] = "MATH";
        rigol.Answers[":WAVeform:MODE?"] = "MAX";
        rigol.Answers[":WAVeform:FORMat?"] = "WORD";

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, 100_000, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Equal(":WAVeform:STARt 101", rigol.Sent.Last(sent => sent.StartsWith(":WAVeform:STARt ", StringComparison.Ordinal)));
        Assert.Equal(":WAVeform:STOP 700", rigol.Sent.Last(sent => sent.StartsWith(":WAVeform:STOP ", StringComparison.Ordinal)));
        Assert.Equal(":WAVeform:SOURce MATH", rigol.Sent.Last(sent => sent.StartsWith(":WAVeform:SOURce ", StringComparison.Ordinal)));
        Assert.Equal(":WAVeform:MODE MAX", rigol.Sent.Last(sent => sent.StartsWith(":WAVeform:MODE ", StringComparison.Ordinal)));
        Assert.Equal(":WAVeform:FORMat WORD", rigol.Sent.Last(sent => sent.StartsWith(":WAVeform:FORMat ", StringComparison.Ordinal)));
    }

    // Not in one burst (the DS2202A, 2026-12-01: the read range behind the mode change was lost): each step waited for with
    // "*OPC?" and each setting read back - the read range while the mode is still the memory's, RAW, and read back once
    // more after the mode found.
    [Fact]
    public async Task Each_step_of_the_put_back_is_waited_for_and_each_setting_read_back()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP");

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);

        List<string> putBack = rigol.Sent.Skip(rigol.Sent.LastIndexOf(":WAVeform:DATA?") + 1).ToList();
        Assert.Equal(
            [
                ":WAVeform:SOURce CHAN1", "*OPC?", ":WAVeform:SOURce?",
                ":WAVeform:STARt 1", "*OPC?", ":WAVeform:STOP 1400", "*OPC?", ":WAVeform:STARt?", ":WAVeform:STOP?",
                ":WAVeform:MODE NORM", "*OPC?", ":WAVeform:MODE?",
                ":WAVeform:STARt?", ":WAVeform:STOP?",
                ":WAVeform:FORMat BYTE", "*OPC?", ":WAVeform:FORMat?",
                ":TRIGger:SWEep AUTO", "*OPC?", ":TRIGger:SWEep?",
                ":RUN", "*OPC?",
                ":ACQuire:MDEPth 14000", "*OPC?", ":ACQuire:MDEPth?",
                ":TRIGger:STATus?",
            ],
            putBack);
    }

    // A range the change back to the screen's mode did not keep is set once more in RAW, and the mode found after it.
    [Fact]
    public async Task A_range_the_mode_change_did_not_keep_is_set_again_in_RAW()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP") { FirstModeChangeTakesTheRangeBack = true };

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Equal(("1", "1400", "NORM"), (rigol.Answers[":WAVeform:STARt?"], rigol.Answers[":WAVeform:STOP?"], rigol.Answers[":WAVeform:MODE?"]));
        List<string> putBack = rigol.Sent.Skip(rigol.Sent.LastIndexOf(":WAVeform:DATA?") + 1).Where(sent => !sent.EndsWith('?')).ToList();
        Assert.Equal(
            [
                ":WAVeform:SOURce CHAN1", ":WAVeform:STARt 1", ":WAVeform:STOP 1400", ":WAVeform:MODE NORM",
                ":WAVeform:MODE RAW", ":WAVeform:STARt 1", ":WAVeform:STOP 1400", ":WAVeform:MODE NORM",
            ],
            putBack.Take(8));
    }

    // The real DS2202A's ways, on SimulatedRigol: the screen's read range refused after a deep read while the mode is the
    // screen's, and "STOP" said for a while after ":RUN" - the capture returns with the scope as found and running again.
    [Fact]
    public async Task A_scope_that_loses_a_burst_and_is_slow_to_run_is_put_back_and_runs_before_the_capture_returns()
    {
        var rigol = new SimulatedRigol { RefusesScreensReadRangeAfterADeepRead = true, LooksStoppedAfterRun = 5 };
        var before = new Dictionary<string, string>(rigol.State);

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(140_000, 100_000, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Equal(before, rigol.State);
        Assert.Equal("TD", await rigol.QueryLineAsync(":TRIGger:STATus?", CancellationToken.None));
    }

    // "around the trigger": the 100,000 points centred on it - the trigger then at point 50,000 of the part, at 0 s.
    [Fact]
    public async Task Around_the_trigger_only_that_part_is_read()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP");

        DeepTrace trace = await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, 100_000, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Equal(100_000, trace.Count);
        Assert.Equal(rigol.Codes[250_000..350_000], trace.Codes);
        Assert.Equal(50_000, trace.IndexAt(0));
        Assert.Contains(":WAVeform:STARt 250001", rigol.Sent);
        Assert.Contains(":WAVeform:STOP 350000", rigol.Sent);
    }

    // ###########################################################################################
    // A memory of 14 divisions of 10 ms takes 0.14 s to fill, whatever is said before that (2026-12-02: the DS2202A said "STOP" at once
    // there, its memory holding nothing) - seen triggered or not.
    // ###########################################################################################
    [Theory]
    [InlineData(1e-2, "STOP", 12)]
    [InlineData(1e-2, "TD", 7)]
    [InlineData(1e-6, "STOP", 6)]
    [InlineData(1e-6, "TD", 2)]
    public async Task A_stop_before_the_memory_can_have_filled_is_not_the_end(double secondsPerDivision, string first, int looked)
    {
        var rigol = new FakeDeepRigol(first, "STOP");

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings with { SecondsPerDivision = secondsPerDivision }, Channel, _ => { }, CancellationToken.None);

        Assert.Equal(looked, rigol.Sent.SkipWhile(sent => sent != ":SINGle").TakeWhile(sent => sent != ":WAVeform:SOURce CHANnel1").Count(sent => sent == ":TRIGger:STATus?"));
    }

    // A memory that says it holds nothing yet is asked again; one that never holds anything is said, and the scope put back.
    [Fact]
    public async Task An_empty_memory_is_asked_again_and_said_when_it_stays_empty()
    {
        var late = new FakeDeepRigol("WAIT", "STOP") { EmptyFor = 3 };
        DeepTrace trace = await new DeepMemoryReader(late, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);
        Assert.Equal(600_000, trace.Count);

        var empty = new FakeDeepRigol("WAIT", "STOP") { EmptyFor = int.MaxValue };
        InvalidOperationException said = await Assert.ThrowsAsync<InvalidOperationException>(() =>
            new DeepMemoryReader(empty, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause).CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None));
        Assert.Contains("empty", said.Message, StringComparison.Ordinal);
        Assert.Equal(PutBack, Commands(empty).TakeLast(PutBack.Length));
    }

    // A capture's 0 s is its trigger, which the memory's own is not: the crossing near it, in a run and outside one (DeepTrigger).
    [Fact]
    public async Task A_captures_0_is_its_trigger()
    {
        VirtualScopeSettings crossed = Settings with { TriggerLevel = 0.75 };

        DeepTrace trace = await new DeepMemoryReader(new FakeDeepRigol("WAIT", "STOP"), SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, crossed, Channel, _ => { }, CancellationToken.None);
        DeepTrace inRun = (await new DeepMemoryReader(new FakeDeepRigol("WAIT", "STOP"), SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureInRunAsync(new DeepMemoryRun(), 1_400_000, crossed, Channel, _ => true, _ => { }, _ => { }, CancellationToken.None))!;

        long zero = trace.IndexAt(0);
        Assert.NotEqual(300_000, zero);
        Assert.True(trace.VoltsOf(trace.Codes[zero]) <= 0.75 && trace.VoltsOf(trace.Codes[zero + 1]) >= 0.75, $"{zero}");
        Assert.Equal(trace.SecondsAt(0), inRun.SecondsAt(0), 15);
        Assert.Equal(trace.Codes, inRun.Codes);
    }

    // The depth already as asked is not set - nor set back - and a scope found stopped is left stopped.
    [Fact]
    public async Task A_depth_already_set_and_a_scope_found_stopped_are_left_as_they_are()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP") { StatusBefore = "STOP" };
        rigol.Answers[":ACQuire:MDEPth?"] = "1400000";

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":ACQuire:MDEPth ", StringComparison.Ordinal));
        Assert.DoesNotContain(":RUN", rigol.Sent);
    }

    // Found stopped with another depth: it runs only to have its depth set and set back - one set while stopped it does not take (code
    // review, 2026-12-23) - then is stopped again.
    [Fact]
    public async Task A_scope_found_stopped_runs_only_to_have_its_depth_set_and_set_back()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP") { StatusBefore = "STOP" };

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Equal([":RUN", ":ACQuire:MDEPth 1400000", ":SINGle"], Commands(rigol).Take(3));
        Assert.Equal([":TRIGger:SWEep AUTO", ":RUN", ":ACQuire:MDEPth 14000", ":STOP"], Commands(rigol).TakeLast(4));
    }

    // On a session opened anew in a run it may have been switched off since, and stopped: asked, and run before its depth is set again.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task On_a_new_session_a_stopped_scope_runs_before_its_depth_is_set_again(bool isStopped)
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP", "WAIT", "STOP");
        var reader = new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause);
        var run = new DeepMemoryRun();
        await reader.CaptureInRunAsync(run, 1_400_000, Settings, Channel, _ => true, _ => { }, _ => { }, CancellationToken.None);
        run.IsOnNewSession = true;
        if (isStopped)
        {
            await rigol.SendAsync(":STOP", CancellationToken.None);
        }

        rigol.Sent.Clear();
        await reader.CaptureInRunAsync(run, 1_400_000, Settings, Channel, _ => true, _ => { }, _ => { }, CancellationToken.None);

        string[] first = isStopped ? [":RUN", ":ACQuire:MDEPth 1400000", ":SINGle"] : [":ACQuire:MDEPth 1400000", ":SINGle"];
        Assert.Equal(first, Commands(rigol).Take(first.Length));
    }

    // Triggered and filled between two looks: only ever "STOP" - taken as done once the grace is over, triggered all the same.
    // Found running, the stop can only be the acquisition's own, and the wait is short (2026-12-02); found stopped it is the whole.
    [Theory]
    [InlineData("AUTO", 6)]
    [InlineData("TD", 6)]
    [InlineData("STOP", 51)]
    public async Task A_scope_that_stopped_at_once_is_taken_as_triggered_after_the_grace(string found, int looked)
    {
        var rigol = new FakeDeepRigol("STOP") { StatusBefore = found };
        var stages = new List<DeepCaptureStage>();

        await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, stage => stages.Add(stage.Stage), CancellationToken.None);

        int looks = rigol.Sent.SkipWhile(sent => sent != ":SINGle").TakeWhile(sent => sent != ":WAVeform:SOURce CHANnel1").Count(sent => sent == ":TRIGger:STATus?");
        Assert.Equal(looked, looks);
        Assert.Equal([DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full], stages.Take(3));
    }

    // A pin whose level never crosses the trigger level: the model's "force trigger" goes once the acquisition has waited
    // ForceAfter, and the memory filled then is read - the blocks the model's own size.
    [Fact]
    public async Task A_signal_that_never_triggers_is_forced_after_a_while()
    {
        var rigol = new FakeDeepRigol("WAIT");
        DeepMemoryProfile profile = SimulatedRigol.Ds2202A with { PointsPerRead = 100_000 };

        DeepTrace trace = await new DeepMemoryReader(rigol, profile, SimulatedRigol.Commands, NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None);

        Assert.Single(rigol.Sent, sent => sent == ":TFORce");
        int looksBefore = rigol.Sent.TakeWhile(sent => sent != ":TFORce").Count(sent => sent == ":TRIGger:STATus?") - 1;
        Assert.Equal((int)(DeepMemoryReader.ForceAfter / DeepMemoryReader.PollEvery) - 1, looksBefore);
        Assert.Equal(6, rigol.Sent.Count(sent => sent == ":WAVeform:DATA?"));
        Assert.Equal(600_000, trace.Count);
        Assert.Equal(14, trace.ScreenDivisions);
    }

    // Measured on a DS2202A, nothing triggering: "AUTO" at 122 ms after ":SINGle", "TD" at 190 ms, "WAIT" from 518 ms on. The
    // "TD" was none: taken as one, the force would never go, and the capture wait for ever.
    [Fact]
    public async Task A_trigger_said_and_taken_back_is_waited_for_again_and_forced()
    {
        var rigol = new FakeDeepRigol("AUTO", "TD", "TD", "WAIT");
        var stages = new List<DeepCaptureStage>();

        DeepTrace trace = await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.Commands, NoPause)
            .CaptureAsync(1_400_000, null, Settings, Channel, step => stages.Add(step.Stage), CancellationToken.None);

        Assert.Single(rigol.Sent, sent => sent == ":TFORce");
        Assert.Equal(600_000, trace.Count);
        Assert.Equal(
            [DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full],
            stages.Take(5));
    }

    // ###########################################################################################
    // An automatic run (owner request, 2026-12-02: "can this be faster"): the depth is set once, the points round the trigger come first
    // and the rest after, the capture is handed over before the scope is on its way back - to its live screen alone, waited for no
    // longer than that takes - and only the run's end puts back what the first capture found.
    // ###########################################################################################
    [Fact]
    public async Task A_run_sets_the_depth_once_and_puts_it_back_as_it_ends()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP", "WAIT", "STOP");
        var reader = new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause);
        var run = new DeepMemoryRun();
        var stages = new List<DeepCaptureStage>();
        int sentAsRead = 0;

        DeepTrace? first = await reader.CaptureInRunAsync(
            run, 1_400_000, Settings, Channel, _ => true, _ => sentAsRead = rigol.Sent.Count, step => stages.Add(step.Stage), CancellationToken.None);

        Assert.Equal(rigol.Codes, first!.Codes);
        Assert.Equal(rigol.Codes.Length, first.Count);
        Assert.Equal(300_000, first.IndexAt(0));
        Assert.True(sentAsRead < rigol.Sent.Count);
        Assert.Equal(
            [":WAVeform:STARt 1", ":WAVeform:STOP 1400", ":WAVeform:MODE NORM", ":TRIGger:SWEep AUTO", ":RUN"],
            rigol.Sent.Skip(sentAsRead).Where(sent => !sent.EndsWith('?')));
        Assert.Equal([DeepCaptureStage.Waiting, DeepCaptureStage.Triggered, DeepCaptureStage.Full, DeepCaptureStage.Reading], stages.Distinct());
        Assert.Contains(":ACQuire:MDEPth 1400000", rigol.Sent);

        rigol.Sent.Clear();
        Assert.NotNull(await reader.CaptureInRunAsync(run, 1_400_000, Settings, Channel, _ => true, _ => { }, _ => { }, CancellationToken.None));
        Assert.DoesNotContain(rigol.Sent, sent => sent.StartsWith(":ACQuire:MDEPth", StringComparison.Ordinal));
        Assert.DoesNotContain(":WAVeform:SOURce?", rigol.Sent.Take(2));

        await reader.EndRunAsync(run);
        Assert.Equal(PutBack, Commands(rigol).TakeLast(PutBack.Length));

        // Ended, it is over: nothing more is put back.
        rigol.Sent.Clear();
        await reader.EndRunAsync(run);
        Assert.Empty(rigol.Sent);
    }

    // Found stopped, it runs between the captures - the next pin is felt on its live screen - and is stopped again as the run ends.
    [Fact]
    public async Task A_run_found_stopped_runs_between_the_captures_and_is_stopped_as_it_ends()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP") { StatusBefore = "STOP" };
        rigol.Answers[":ACQuire:MDEPth?"] = "1400000";
        var reader = new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause);
        var run = new DeepMemoryRun();

        await reader.CaptureInRunAsync(run, 1_400_000, Settings, Channel, _ => true, _ => { }, _ => { }, CancellationToken.None);
        Assert.Equal(":RUN", Commands(rigol).Last());

        await reader.EndRunAsync(run);
        Assert.Equal(":STOP", Commands(rigol).Last());
    }

    // The probe slipped, as the points round the trigger tell: nothing more is read, nothing said to be full - so nothing sounds
    // "lift" - and the scope is back on its live screen.
    [Fact]
    public async Task A_capture_that_slipped_is_read_no_further()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP");
        var stages = new List<DeepCaptureStage>();
        DeepTrace? asked = null;

        DeepTrace? trace = await new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause).CaptureInRunAsync(
            new DeepMemoryRun(),
            1_400_000,
            Settings,
            Channel,
            part =>
            {
                asked = part;
                return false;
            },
            _ => Assert.Fail("Handed over."),
            step => stages.Add(step.Stage),
            CancellationToken.None);

        Assert.Null(trace);
        Assert.Equal(DeepMemoryReader.FirstPointsInARun, asked!.Count);
        Assert.Equal(DeepMemoryReader.FirstPointsInARun / 2, asked.IndexAt(0));
        Assert.Single(rigol.Sent, sent => sent == ":WAVeform:DATA?");
        Assert.DoesNotContain(DeepCaptureStage.Full, stages);
        Assert.Equal(":RUN", Commands(rigol).Last());
    }

    // "Cancel" while waiting for the trigger: nothing is read, and the scope is put back.
    [Fact]
    public async Task Called_off_while_waiting_nothing_is_read_and_the_scope_is_put_back()
    {
        var rigol = new FakeDeepRigol("WAIT");
        using var cancel = new CancellationTokenSource();
        int pauses = 0;
        Task PauseThenCancel(TimeSpan pause, CancellationToken token)
        {
            if (++pauses == 3)
            {
                cancel.Cancel();
            }

            token.ThrowIfCancellationRequested();
            return Task.CompletedTask;
        }

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: PauseThenCancel).CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, cancel.Token));

        Assert.DoesNotContain(":WAVeform:DATA?", rigol.Sent);
        Assert.Equal(PutBack, Commands(rigol).TakeLast(PutBack.Length));
    }

    // ###########################################################################################
    // *** CALLED OFF ONLY BETWEEN TWO EXCHANGES (2026-12-02). *** A read given up halfway leaves the rest of its answer on the
    // connection, and all asked after it - the put-back first - get the answer before. So calling it off in the middle of a
    // block sees that block through, and no exchange is ever handed the caller's own token.
    // ###########################################################################################
    [Fact]
    public async Task Called_off_in_the_middle_of_a_block_the_block_is_seen_through()
    {
        using var cancel = new CancellationTokenSource();
        var rigol = new CancelledMidBlock(new FakeDeepRigol("WAIT", "STOP"), cancel);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause).CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, cancel.Token));

        Assert.Equal(1, rigol.Blocks);
        Assert.False(rigol.GivenUp);
    }

    // Called off as the first block is asked for - and whether any exchange was given up for it.
    private sealed class CancelledMidBlock(IScopeClient scope, CancellationTokenSource cancel) : IScopeClient
    {
        public int Blocks { get; private set; }

        public bool GivenUp { get; private set; }

        public Task SendAsync(string commandText, CancellationToken cancellationToken) => scope.SendAsync(commandText, cancellationToken);

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => scope.QueryLineAsync(commandText, cancellationToken);

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Blocks++;
            cancel.Cancel();
            this.GivenUp |= cancellationToken.IsCancellationRequested;
            return scope.QueryBinaryBlockAsync(commandText, cancellationToken);
        }
    }

    // A block that comes back short ends the capture - and the scope is still put back.
    [Fact]
    public async Task A_block_that_comes_back_short_fails_the_capture_and_the_scope_is_put_back()
    {
        var rigol = new FakeDeepRigol("WAIT", "STOP") { CutBlockAt = 250_001 };

        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            new DeepMemoryReader(rigol, SimulatedRigol.Ds2202A, SimulatedRigol.NoForce, pause: NoPause).CaptureAsync(1_400_000, null, Settings, Channel, _ => { }, CancellationToken.None));

        Assert.Equal(PutBack, Commands(rigol).TakeLast(PutBack.Length));
    }
}
