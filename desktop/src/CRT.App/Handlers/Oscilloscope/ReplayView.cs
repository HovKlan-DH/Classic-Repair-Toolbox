using System;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // HOW A RECORDING IS REPLAYED (owner request, 2026-11-30: "when doing the replay, I want to be able to set the knobs and dials,
    // so I can "simulate" the data captured"): the time per division, the volts per division, the trigger level and its edge its traces
    // are drawn by. It starts as captured; the dials, keys and wheel step it as they step the oscilloscope, AND ONLY TO WHAT CAN BE SET
    // ON ONE (owner request, 2026-12-03) - the model's lists (ScopeSteps), the 0.25 V trigger steps within an oscilloscope's reach, 0 V
    // by ZeroPosition. Drawn by it (VirtualScopeView), the trace keeps its position in divisions.
    //
    // THE WHEEL ZOOMS WHERE THE POINTER IS (owner request, 2026-12-04: "I think that I actually want the zoom to follow the mouse pointer,
    // and then it is okay to move the horizontal trigger outside of view" - the trigger was kept in the middle from 2026-12-03 until then):
    // the moment under the pointer stays under it (Zoomed), so the trigger moves off the middle - TimeOffset, the time in the middle of the
    // screen from the trigger, more than 0 later, as an oscilloscope's horizontal position - snapped to a tenth of a division, and held so
    // that the screen shows as much of the recording as it can. A dial turned zooms about the middle of the screen, as an oscilloscope's
    // does. "As captured" puts the trigger back in the middle. Where in the recording, is the trigger looked at (DeepReplay). A DRAG MOVES IT
    // TOO (MovedTo; owner question, 2026-12-04: "shouldn't it then update the timing in the graph, as I am moving the entire graph?"): the
    // trace, its trigger and its times together, as a stopped oscilloscope's horizontal position - it moved to another trigger until then.
    //
    // And HOW FAR ITS 0 V IS MOVED (ZeroDivisions, up more than 0; owner request, 2026-12-02): from where it was captured.
    //
    // A view with the trigger it is looked at is what a baseline's picture can be drawn by (PictureOf, OfPicture - RecordingView).
    // ###########################################################################################
    public sealed record ReplayView(
        double SecondsPerDivision, double VoltsPerDivision, double? TriggerLevel, string TriggerSlope = TriggerEdges.Rising, double ZeroDivisions = 0,
        PulseTrigger? Pulse = null, double TimeOffset = 0)
    {
        // Zoomed in no further than so many points across the screen.
        public const int LeastPointsAcross = 12;

        // A trigger level reaches so far from the middle of the screen, as an oscilloscope's does.
        public const double TriggerReachDivisions = 5;

        // As a deep capture was taken: the oscilloscope's screen at that moment - a pulse it was triggered on too.
        public static ReplayView Of(DeepTrace trace) => new(
            trace.Settings.SecondsPerDivision,
            trace.Channel.VoltsPerDivision,
            trace.Settings.TriggerLevel,
            trace.Settings.TriggerSlope,
            Pulse: trace.Settings.Pulse);

        // ###########################################################################################
        // The view a baseline's picture is drawn by, and the trigger it is drawn around: what its row says (RecordingView), else as captured.
        // ###########################################################################################
        public static (ReplayView View, double Moment) OfPicture(DeepTrace trace, string? thumbnailView) =>
            RecordingView.TryRead(thumbnailView) is { } kept
                ? (new ReplayView(
                    kept.SecondsPerDivision, kept.VoltsPerDivision, kept.TriggerLevel,
                    kept.Edge is null ? trace.Settings.TriggerSlope : TriggerEdges.Of(kept.Edge), kept.ZeroDivisions, kept.Pulse, kept.TimeOffset), kept.TriggerSeconds)
                : (ReplayView.Of(trace), 0);

        // What a baseline's row says for this view around the trigger at `moment` - "" as captured, the capture's own trigger being the one
        // a thousandth of a division from it too: a trigger found in the recording lies between two of its points.
        public string PictureOf(DeepTrace trace, double moment) =>
            this == ReplayView.Of(trace) && Math.Abs(moment) < this.SecondsPerDivision / 1000
                ? string.Empty
                : new RecordingView(
                    this.SecondsPerDivision, this.VoltsPerDivision, this.TriggerLevel, moment, this.ZeroDivisions,
                    this.TriggerSlope == trace.Settings.TriggerSlope ? null : TriggerEdges.Word(this.TriggerSlope), this.Pulse, this.TimeOffset).ToText();

        // What a baseline shown by this view says it is set to.
        public ScopeSettingsReading Settings => new(this.SecondsPerDivision, this.VoltsPerDivision, this.TriggerLevel);

        // ###########################################################################################
        // Zoomed by `steps` of the oscilloscope's times per division, more than 0 out: in as far as LeastPointsAcross, out to the first that
        // has the whole recording across the screen - where the pointer is, `pointed` divisions right of the middle of the screen, on the
        // trace drawn around the trigger at `moment`: what is under the pointer stays there, the trigger moving with the rest.
        // ###########################################################################################
        public ReplayView Zoomed(OscilloscopeEntry? model, DeepTrace trace, int steps, double pointed = 0, double moment = 0)
        {
            double whole = trace.SecondsAt(trace.Count - 1) - trace.SecondsAt(0);
            double seconds = this.SecondsPerDivision;

            for (int i = 0; i < Math.Abs(steps); i++)
            {
                if (ScopeSteps.NextTimeDiv(model, seconds, steps > 0) is not double next ||
                    (steps > 0 ? seconds * trace.ScreenDivisions >= whole : next * trace.ScreenDivisions < LeastPointsAcross * trace.Preamble.XIncrement))
                {
                    break;
                }

                seconds = next;
            }

            if (seconds == this.SecondsPerDivision)
            {
                return this;
            }

            double offset = ScopeSnap.To(this.TimeOffset + pointed * (this.SecondsPerDivision - seconds), ScopeSnap.SecondsStep(seconds));

            return this with { SecondsPerDivision = seconds, TimeOffset = ReplayView.Kept(offset, seconds * trace.ScreenDivisions / 2, trace, moment) };
        }

        // ###########################################################################################
        // Moved so that the middle of the screen is `offset` from the trigger at `moment` - as a stopped oscilloscope's horizontal position
        // moves its trace, the trigger and the times with it (owner question, 2026-12-04: "shouldn't it then update the timing in the graph, as I
        // am moving the entire graph? Likewise the horizontal trigger does not move?") - a tenth of a division at a time, and kept as a zoom is.
        // ###########################################################################################
        public ReplayView MovedTo(double offset, DeepTrace trace, double moment) =>
            this with { TimeOffset = this.KeptOffset(ScopeSnap.To(offset, ScopeSnap.SecondsStep(this.SecondsPerDivision)), trace, moment) };

        // `offset` kept so that the screen shows as much of the recording as it can - not snapped, as a drag goes on from it.
        public double KeptOffset(double offset, DeepTrace trace, double moment) =>
            ReplayView.Kept(offset, this.SecondsPerDivision * trace.ScreenDivisions / 2, trace, moment);

        // ###########################################################################################
        // Where the middle of a screen `half` seconds either side of it may stand, from the trigger at `moment`, for the screen to show as
        // much of the recording as it can: all of it where the recording is narrower, else nothing past its ends.
        // ###########################################################################################
        private static double Kept(double offset, double half, DeepTrace trace, double moment)
        {
            double from = trace.SecondsAt(0) - moment;
            double to = trace.SecondsAt(trace.Count - 1) - moment;

            return to - from <= 2 * half ? Math.Clamp(offset, to - half, from + half) : Math.Clamp(offset, from + half, to - half);
        }

        // ###########################################################################################
        // The view after a dial turned or a key pressed - itself where there is no step to take - of a channel captured as `captured`.
        // ###########################################################################################
        public ReplayView With(OscilloscopeEntry? model, VirtualScopeControl control, VirtualScopeChannelSettings captured)
        {
            switch (control)
            {
                case VirtualScopeControl.TriggerLevelUp or VirtualScopeControl.TriggerLevelDown when this.TriggerLevel is double level:
                    return this with { TriggerLevel = this.Reached(level, control == VirtualScopeControl.TriggerLevelUp ? 1 : -1, captured) };

                case VirtualScopeControl.TimeDivLonger or VirtualScopeControl.TimeDivShorter:
                    return this with
                    {
                        SecondsPerDivision = ScopeSteps.NextTimeDiv(model, this.SecondsPerDivision, control == VirtualScopeControl.TimeDivLonger) ?? this.SecondsPerDivision,
                    };

                case VirtualScopeControl.VoltsDivUp or VirtualScopeControl.VoltsDivDown:
                    return this with
                    {
                        VoltsPerDivision = ScopeSteps.NextVoltsDiv(model, this.VoltsPerDivision, control == VirtualScopeControl.VoltsDivUp) ?? this.VoltsPerDivision,
                    };

                case VirtualScopeControl.VoltsDivOne or VirtualScopeControl.VoltsDivTwo:
                    double wanted = control == VirtualScopeControl.VoltsDivOne ? 1.0 : 2.0;
                    return model is null || ScopeValueMapper.TryGetSupportedVoltsDivValue(model, wanted, out _) ? this with { VoltsPerDivision = wanted } : this;

                case VirtualScopeControl.ZeroUp or VirtualScopeControl.ZeroDown:
                    double offset = this.OffsetFor(captured);
                    double moved = ZeroPosition.Moved(offset, this.VoltsPerDivision, control == VirtualScopeControl.ZeroUp ? 1 : -1);
                    return this with { ZeroDivisions = this.ZeroDivisions + (moved - offset) / this.VoltsPerDivision };

                default:
                    return this;
            }
        }

        // A step of the trigger level, no further than an oscilloscope's reach - where one captured beyond it stays until it is brought back.
        private double Reached(double level, int direction, VirtualScopeChannelSettings captured)
        {
            const double Step = ScopeFormatting.TriggerLevelStepVolts;
            double offset = this.OffsetFor(captured);
            double reach = TriggerReachDivisions * this.VoltsPerDivision;
            double next = ScopeFormatting.GetNextSnappedTriggerLevelVolts(level, direction);

            return direction > 0
                ? Math.Max(level, Math.Min(next, ScopeFormatting.TriggerSteps(Math.Floor((reach - offset) / Step))))
                : Math.Min(level, Math.Max(next, ScopeFormatting.TriggerSteps(Math.Ceiling((-reach - offset) / Step))));
        }

        // ###########################################################################################
        // A trace's offset in volts drawn at this view's volts per division - the same position in divisions as captured,
        // as the oscilloscope keeps a channel's position when its scale is turned - and moved up or down from there.
        // ###########################################################################################
        public double OffsetFor(VirtualScopeChannelSettings captured) =>
            (captured.VoltsPerDivision > 0 ? captured.Offset * this.VoltsPerDivision / captured.VoltsPerDivision : captured.Offset) +
            this.ZeroDivisions * this.VoltsPerDivision;
    }
}
