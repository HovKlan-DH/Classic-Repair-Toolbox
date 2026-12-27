using Handlers.DataHandling;
using System;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE OSCILLOSCOPE AS THE COMPONENT PANE'S BASELINES USE IT - the "Oscilloscope" tab's session (TabOscilloscope.Baselines.cs),
    // a fake in a test. "Capture again" on a baseline (ComponentPane.BaselineRun.cs) and "Capture from oscilloscope pin-by-pin"
    // (BaselineCaptureWindow).
    // ###########################################################################################
    internal interface IBaselineScope
    {
        // The screen as PNG bytes - null, the reason in the "Oscilloscope" tab's output.
        Task<byte[]?> CaptureAsync(CancellationToken cancellationToken);

        // What it is set to - each value null when its model cannot ask it or it did not answer.
        Task<ScopeSettingsReading> ReadSettingsAsync(CancellationToken cancellationToken);

        // Set as `baseline` was measured: its T/DIV, V/DIV and trigger level, those it has - sent every time it is asked, though they
        // were the last sent, as the knobs may have been turned by hand since (code review, 2026-11-21).
        Task ApplyAsync(ComponentImageEntry baseline, CancellationToken cancellationToken);

        // The component info window's keys (Controlling-oscilloscope-with-keyboard): the trigger level a step up (+1) or down
        // (-1), the time per division a step through its model's list - the popup's "+" key sends -1, its "-" key +1 - the
        // volts per division set to a value of its model's list, and a command of the model's run (clear statistics, single, run).
        void StepTriggerLevel(int direction);

        void StepTimeDiv(int offset);

        void SetVoltsDiv(double volts);

        Task RunCommandAsync(ScopeCommandPalette command, CancellationToken cancellationToken);

        // ###########################################################################################
        // DEEP CAPTURE (the deep capture plan, phase 3, 2026-12-02) - the memory a pin's capture reads on the oscilloscope connected,
        // null where none is offered: only a model whose values CRT can read has one.
        // ###########################################################################################
        DeepMemoryProfile? DeepCapture { get; }

        // The model connected, whose steps a replay is turned by - null with none.
        OscilloscopeEntry? Model { get; }

        // One reading of the live screen, its settings read again first when asked, and the trigger's status after it when asked -
        // null with no session.
        Task<LiveReading?> ReadLiveAsync(bool readSettings, bool readStatus, CancellationToken cancellationToken);

        // Where 0 V stands on its screen, so many steps up or down (ZeroPosition) - with a deep capture offered.
        void StepZero(int steps);

        // Where 0 V stands, set to `volts` from the middle - steps asked for before it no more, those after it from there.
        void SetZero(double volts);

        // What it triggers on, set (owner request, 2026-12-04): an edge, or a pulse by its width, at `level` where that is known - with a deep
        // capture offered; the latest asked for wins over one not sent yet.
        void SetTrigger(string edge, PulseTrigger? pulse, double? level);

        // No more live readings for now: the oscilloscope's waveform reader put back as it was found.
        Task EndLiveAsync();

        // ###########################################################################################
        // One deep capture as the oscilloscope is set - or, of a pin that never triggers, the screen's points alone (owner decision,
        // 2026-12-01) - `progress` told of its steps, on any thread. Called off, it ends at the next
        // exchange with the oscilloscope put back, and gives neither a capture nor a problem.
        //
        // `inRun`, in an automatic run: given as soon as it is read, the oscilloscope on its way back to its live screen meanwhile - and
        // put back as it was found only by EndDeepRunAsync.
        // ###########################################################################################
        Task<DeepCaptureResult> CaptureDeepAsync(Action<DeepCaptureProgress> progress, DeepCaptureInRun? inRun, CancellationToken cancellationToken);

        // The automatic run over: the oscilloscope as it was found before the run's first capture.
        Task EndDeepRunAsync();

        // A sound for whoever has their eyes on the board.
        void Beep(CaptureBeep beep);

        // Said out loud for them, in turn with the sounds (CaptureVoice).
        void Say(CaptureSaying saying);
    }

    // The live screen, and the trigger's status ("" when it was not asked).
    public sealed record LiveReading(VirtualScopeFrame Frame, string TriggerStatus);

    // A deep capture taken, or why none was - neither for one called off, nor for one the probe slipped off as it was taken.
    public sealed record DeepCaptureResult(DeepTrace? Trace, string? Problem, bool HasSlipped = false);

    // A capture of an automatic run: the settings the oscilloscope was read to have a moment ago (null: read first), and whether the part
    // of it round its trigger is of the pin - false, and the probe has slipped. `KeepsSteadyScreen` false: a pin that never triggers is
    // captured from its memory all the same, never its screen's points alone - a round going by the probe alone, which shows every pin in
    // full detail (AutomaticView.DetailTimeDiv; owner report, 2026-12-10: a steady pin kept as its 1,400 screen points "has lost so much
    // detail").
    public sealed record DeepCaptureInRun(VirtualScopeSettings? Settings, Func<DeepTrace, bool> IsGood, bool KeepsSteadyScreen = true);
}
