using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The oscilloscope as the component pane's baselines use it (IBaselineScope) - no network: its screen and what it says it
// is set to are what the test gives it, and every setting and key sent to it is noted.
// ###########################################################################################
internal sealed class FakeBaselineScope : IBaselineScope
{
    // A 1 x 1 PNG - enough for a thumbnail to be decoded from.
    internal static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    // The screen a capture brings - null or empty for one that brings nothing.
    public byte[]? Screen { get; set; } = FakeBaselineScope.Png;

    // What the oscilloscope says it is set to.
    public ScopeSettingsReading Settings { get; set; } = new(null, null, null);

    public int Captures { get; private set; }

    public List<ComponentImageEntry> Applied { get; } = [];

    public List<int> TriggerSteps { get; } = [];

    public List<int> TimeDivSteps { get; } = [];

    // Set, a capture waits for it - a test does something while one is being taken.
    public TaskCompletionSource<byte[]?>? CaptureGate { get; set; }

    public Task<byte[]?> CaptureAsync(CancellationToken cancellationToken)
    {
        this.Captures++;
        return this.CaptureGate?.Task ?? Task.FromResult(this.Screen);
    }

    public Task<ScopeSettingsReading> ReadSettingsAsync(CancellationToken cancellationToken) => Task.FromResult(this.Settings);

    // Set, setting the oscilloscope for a pin waits for it - a capture waits for that in turn, with no "please wait" up yet.
    public TaskCompletionSource? ApplyGate { get; set; }

    public Task ApplyAsync(ComponentImageEntry baseline, CancellationToken cancellationToken)
    {
        this.Applied.Add(baseline);
        this.thisTimeDivSet = baseline.TimeDiv is { Length: > 0 } timeDiv ? timeDiv : this.thisTimeDivSet;
        this.thisVoltsDivSet = baseline.VoltsDiv is { Length: > 0 } voltsDiv ? voltsDiv : this.thisVoltsDivSet;
        return this.ApplyGate?.Task ?? Task.CompletedTask;
    }

    // The time per division set last, as written ("20ms") - and the volts a division ("2V").
    private string? thisTimeDivSet;
    private string? thisVoltsDivSet;

    public void StepTriggerLevel(int direction) => this.TriggerSteps.Add(direction);

    public void StepTimeDiv(int offset) => this.TimeDivSteps.Add(offset);

    // A deep capture offered - none, as for a model without its values.
    public DeepMemoryProfile? DeepCapture { get; set; }

    public OscilloscopeEntry? Model { get; set; }

    // The live screen's next readings, the last one given again - none: no session.
    public List<VirtualScopeFrame> LiveFrames { get; } = [];

    public int LiveReads { get; private set; }

    public int LiveEnded { get; private set; }

    // The trigger's status at every reading, and - set - the one frame every reading brings: where the probe is.
    public string TriggerStatus { get; set; } = "AUTO";

    public VirtualScopeFrame? Now { get; set; }

    // The next reading's alone.
    public VirtualScopeFrame? NowOnce { get; set; }

    // The frame every reading brings while the oscilloscope was last set to that time per division ("20ms") - over Now: what a quick
    // look at a pin sees at the longest.
    public Dictionary<string, VirtualScopeFrame> NowAt { get; } = [];

    // Set, the frame every reading brings by the time and the volts a division the oscilloscope was last set to, each as written or
    // null while never set - over NowAt and Now, null for none of its own: what a pin cut off at 1 V a division reads at 2 V.
    public Func<string?, string?, VirtualScopeFrame?>? NowBy { get; set; }

    public int StatusReads { get; private set; }

    public int SettingsReads { get; private set; }

    public Task<LiveReading?> ReadLiveAsync(bool readSettings, bool readStatus, CancellationToken cancellationToken)
    {
        VirtualScopeFrame? frame = this.NowOnce ??
                                   this.NowBy?.Invoke(this.thisTimeDivSet, this.thisVoltsDivSet) ??
                                   (this.thisTimeDivSet is { } set && this.NowAt.TryGetValue(set, out VirtualScopeFrame? at) ? at : null) ??
                                   this.Now ??
                                   (this.LiveFrames.Count == 0 ? null : this.LiveFrames[Math.Min(this.LiveReads, this.LiveFrames.Count - 1)]);
        this.NowOnce = null;
        this.LiveReads++;
        this.StatusReads += readStatus ? 1 : 0;
        this.SettingsReads += readSettings ? 1 : 0;
        return Task.FromResult(frame is null ? null : new LiveReading(frame, readStatus ? this.TriggerStatus : string.Empty));
    }

    public List<CaptureBeep> Beeps { get; } = [];

    public void Beep(CaptureBeep beep) => this.Beeps.Add(beep);

    // What was said out loud, as written ("Pin 14", "Redo pin 14", "Done").
    public List<string> Said { get; } = [];

    public void Say(CaptureSaying saying) => this.Said.Add(saying.Words);

    public Task EndLiveAsync()
    {
        this.LiveEnded++;
        return Task.CompletedTask;
    }

    // What a deep capture brings - the next of DeepResults while there are any - and its steps first. A gate set, it waits for that - or
    // for being called off.
    public DeepCaptureResult DeepResult { get; set; } = new(null, "nothing set");

    public Queue<DeepCaptureResult> DeepResults { get; } = new();

    public List<DeepCaptureProgress> DeepSteps { get; } = [];

    public TaskCompletionSource? DeepGate { get; set; }

    public int DeepCaptures { get; private set; }

    // How each was asked for - null outside a run.
    public List<DeepCaptureInRun?> DeepAsked { get; } = [];

    // The parts round the trigger the next captures of a run are asked about, one after the other - none left, each is good.
    public Queue<DeepTrace> DeepParts { get; } = new();

    public int DeepRunsEnded { get; private set; }

    public Task EndDeepRunAsync()
    {
        this.DeepRunsEnded++;
        return Task.CompletedTask;
    }

    public async Task<DeepCaptureResult> CaptureDeepAsync(Action<DeepCaptureProgress> progress, DeepCaptureInRun? inRun, CancellationToken cancellationToken)
    {
        this.DeepCaptures++;
        this.DeepAsked.Add(inRun);

        if (inRun is not null && this.DeepParts.TryDequeue(out DeepTrace? part) && !inRun.IsGood(part))
        {
            return new DeepCaptureResult(null, null, HasSlipped: true);
        }

        this.DeepSteps.ForEach(progress);

        if (this.DeepGate is { } gate)
        {
            await Task.WhenAny(gate.Task, Task.Delay(Timeout.Infinite, cancellationToken));
        }

        return cancellationToken.IsCancellationRequested ? new DeepCaptureResult(null, null)
            : this.DeepResults.TryDequeue(out DeepCaptureResult? next) ? next
            : this.DeepResult;
    }

    public List<double> VoltsDivSet { get; } = [];

    public List<ScopeCommandPalette> Commands { get; } = [];

    public List<int> ZeroSteps { get; } = [];

    public void StepZero(int steps) => this.ZeroSteps.Add(steps);

    public List<double> ZeroSet { get; } = [];

    public void SetZero(double volts) => this.ZeroSet.Add(volts);

    public List<(string Edge, PulseTrigger? Pulse, double? Level)> TriggersSet { get; } = [];

    public void SetTrigger(string edge, PulseTrigger? pulse, double? level) => this.TriggersSet.Add((edge, pulse, level));

    public void SetVoltsDiv(double volts) => this.VoltsDivSet.Add(volts);

    public Task RunCommandAsync(ScopeCommandPalette command, CancellationToken cancellationToken)
    {
        this.Commands.Add(command);
        return Task.CompletedTask;
    }
}
