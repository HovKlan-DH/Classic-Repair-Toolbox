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
        return this.ApplyGate?.Task ?? Task.CompletedTask;
    }

    public void StepTriggerLevel(int direction) => this.TriggerSteps.Add(direction);

    public void StepTimeDiv(int offset) => this.TimeDivSteps.Add(offset);

    // A deep capture offered - none, as for everybody but the administrator.
    public DeepMemoryProfile? DeepCapture { get; set; }

    public OscilloscopeEntry? Model { get; set; }

    // The live screen's next readings, the last one given again - none: no session.
    public List<VirtualScopeFrame> LiveFrames { get; } = [];

    public int LiveReads { get; private set; }

    public int LiveEnded { get; private set; }

    // The trigger's status at every reading, and - set - the one frame every reading brings: where the probe is.
    public string TriggerStatus { get; set; } = "AUTO";

    public VirtualScopeFrame? Now { get; set; }

    public int StatusReads { get; private set; }

    public Task<LiveReading?> ReadLiveAsync(bool readSettings, bool readStatus, CancellationToken cancellationToken)
    {
        VirtualScopeFrame? frame = this.Now ?? (this.LiveFrames.Count == 0 ? null : this.LiveFrames[Math.Min(this.LiveReads, this.LiveFrames.Count - 1)]);
        this.LiveReads++;
        this.StatusReads += readStatus ? 1 : 0;
        return Task.FromResult(frame is null ? null : new LiveReading(frame, readStatus ? this.TriggerStatus : string.Empty));
    }

    public List<CaptureBeep> Beeps { get; } = [];

    public void Beep(CaptureBeep beep) => this.Beeps.Add(beep);

    public Task EndLiveAsync()
    {
        this.LiveEnded++;
        return Task.CompletedTask;
    }

    // What a deep capture brings, and its steps first. A gate set, it waits for that - or for being called off.
    public DeepCaptureResult DeepResult { get; set; } = new(null, "nothing set");

    public List<DeepCaptureProgress> DeepSteps { get; } = [];

    public TaskCompletionSource? DeepGate { get; set; }

    public int DeepCaptures { get; private set; }

    public async Task<DeepCaptureResult> CaptureDeepAsync(Action<DeepCaptureProgress> progress, CancellationToken cancellationToken)
    {
        this.DeepCaptures++;
        this.DeepSteps.ForEach(progress);

        if (this.DeepGate is { } gate)
        {
            await Task.WhenAny(gate.Task, Task.Delay(Timeout.Infinite, cancellationToken));
        }

        return cancellationToken.IsCancellationRequested ? new DeepCaptureResult(null, null) : this.DeepResult;
    }

    public List<double> VoltsDivSet { get; } = [];

    public List<ScopeCommandPalette> Commands { get; } = [];

    public void SetVoltsDiv(double volts) => this.VoltsDivSet.Add(volts);

    public Task RunCommandAsync(ScopeCommandPalette command, CancellationToken cancellationToken)
    {
        this.Commands.Add(command);
        return Task.CompletedTask;
    }
}
