using System;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A DEEP CAPTURE'S REPLAY IN THE COMPONENT INFO WINDOW, FOLLOWED BY THE OSCILLOSCOPE (owner requests, 2026-12-08: "when I change a setting
    // on the virtual scope, I want it to sync that change to my oscilloscope also, so it is aligned", and "only do sync the oscilloscope, for
    // the "advanced deep capture" stuff, if it has passed the deep capture test in "Oscilloscope" tab"): what a turn of the replay's view
    // sets the oscilloscope to - only what changed.
    //
    //   - T/DIV, V/DIV and the trigger level go to every oscilloscope - its model's own commands, which the "Synchronize oscilloscope" of an
    //     image sends too (IBaselineScope.ApplyAsync).
    //   - WHAT IT TRIGGERS ON AND WHERE 0 V STANDS ONLY WITH `advanced` - "Test deep capture" passed on the model as it is (IBaselineScope
    //     .DeepCapture): their commands are the model's "Deep capture" part. Then a trigger level under a pulse is the pulse's, sent with it
    //     (IBaselineScope.SetTrigger), and 0 V is sent again whenever V/DIV changes, after it: the replay keeps its position in volts as the
    //     scale turns (ReplayView.OffsetFor), and the oscilloscope keeps it in divisions.
    //   - Moving the trace in time (a drag, a double-click) sends nothing: no model has a command for the horizontal position.
    // ###########################################################################################
    internal sealed record ScopeViewState(
        double SecondsPerDivision, double VoltsPerDivision, double? TriggerLevel, string TriggerSlope, PulseTrigger? Pulse, double ZeroVolts)
    {
        // The replay's view of a channel captured as `captured`, as the oscilloscope would be set to it.
        public static ScopeViewState Of(ReplayView view, VirtualScopeChannelSettings captured)
        {
            ArgumentNullException.ThrowIfNull(view);
            ArgumentNullException.ThrowIfNull(captured);

            return new ScopeViewState(view.SecondsPerDivision, view.VoltsPerDivision, view.TriggerLevel, view.TriggerSlope, view.Pulse, view.OffsetFor(captured));
        }
    }

    // What to set - each null where it is not to be sent. `Trigger` what it triggers on with its level; `EdgeTriggerLevel` the level alone.
    internal sealed record ScopeViewChange(
        double? SecondsPerDivision,
        double? VoltsPerDivision,
        double? EdgeTriggerLevel,
        (string Edge, PulseTrigger? Pulse, double? Level)? Trigger,
        double? ZeroVolts)
    {
        // ###########################################################################################
        // From the oscilloscope as it was set by `before` to `now` - null when nothing is to be sent.
        // ###########################################################################################
        public static ScopeViewChange? Between(ScopeViewState before, ScopeViewState now, bool advanced)
        {
            ArgumentNullException.ThrowIfNull(before);
            ArgumentNullException.ThrowIfNull(now);

            bool timeChanged = !ScopeViewChange.Same(before.SecondsPerDivision, now.SecondsPerDivision);
            bool voltsChanged = !ScopeViewChange.Same(before.VoltsPerDivision, now.VoltsPerDivision);
            bool levelChanged = now.TriggerLevel is double level && (before.TriggerLevel is not double was || !ScopeViewChange.Same(was, level));
            bool kindChanged = advanced && (!string.Equals(before.TriggerSlope, now.TriggerSlope, StringComparison.Ordinal) || before.Pulse != now.Pulse);
            bool zeroChanged = advanced && (voltsChanged || !ScopeViewChange.Same(before.ZeroVolts, now.ZeroVolts));

            // What it triggers on, its level with it: picked, or the level of a pulse turned.
            bool sendTrigger = kindChanged || (advanced && levelChanged && now.Pulse is not null);

            var change = new ScopeViewChange(
                timeChanged ? now.SecondsPerDivision : null,
                voltsChanged ? now.VoltsPerDivision : null,
                levelChanged && !sendTrigger ? now.TriggerLevel : null,
                sendTrigger ? (now.TriggerSlope, now.Pulse, now.TriggerLevel) : null,
                zeroChanged ? now.ZeroVolts : null);

            return change == ScopeViewChange.Nothing ? null : change;
        }

        private static readonly ScopeViewChange Nothing = new(null, null, null, null, null);

        // Two settings the same to a millionth of them - steps and snaps put them on the same numbers, an arithmetic's last bits aside.
        private static bool Same(double a, double b) => Math.Abs(a - b) <= 1e-6 * Math.Max(Math.Abs(a), Math.Abs(b)) + 1e-12;
    }
}
