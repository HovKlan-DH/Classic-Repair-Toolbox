using System;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // HOW A RECORDING IS REPLAYED (owner request, 2026-11-30: "when doing the replay, I want to be able to set the knobs and dials,
    // so I can "simulate" the data captured"): the time per division, the volts per division and the trigger level its traces
    // are drawn by. It starts as captured; the dials and keys step it as they step the oscilloscope - the model's lists, the
    // 0.25 V trigger steps, numpad 1 and 2. Drawn by it (VirtualScopeView), the trace keeps its position in divisions.
    //
    // And WHERE IN TIME (TimeOffset, the moment in the middle of the screen, the trigger being 0): a drag on the screen
    // moves it (PannedBy) - through the recording's whole stretch.
    // ###########################################################################################
    public sealed record ReplayView(double SecondsPerDivision, double VoltsPerDivision, double? TriggerLevel, double TimeOffset = 0)
    {
        // As a deep capture was taken: the oscilloscope's screen at that moment.
        public static ReplayView Of(DeepTrace trace) => new(
            trace.Settings.SecondsPerDivision,
            trace.Channel.VoltsPerDivision,
            trace.Settings.TriggerLevel,
            trace.Settings.TimeOffset);

        // ###########################################################################################
        // Moved through time by a drag of `divisions` across the screen: dragged to the right, earlier moments come into view.
        // ###########################################################################################
        public ReplayView PannedBy(double divisions) => this with { TimeOffset = this.TimeOffset - divisions * this.SecondsPerDivision };

        // ###########################################################################################
        // The view after a dial turned or a key pressed - itself where there is no step to take.
        // ###########################################################################################
        public ReplayView With(OscilloscopeEntry model, VirtualScopeControl control)
        {
            switch (control)
            {
                case VirtualScopeControl.TriggerLevelUp or VirtualScopeControl.TriggerLevelDown when this.TriggerLevel is double level:
                    return this with
                    {
                        TriggerLevel = ScopeFormatting.GetNextSnappedTriggerLevelVolts(level, control == VirtualScopeControl.TriggerLevelUp ? 1 : -1),
                    };

                case VirtualScopeControl.TimeDivLonger or VirtualScopeControl.TimeDivShorter:
                    return ScopeValueMapper.TryGetAdjacentTimeDivValue(model, this.SecondsPerDivision, control == VirtualScopeControl.TimeDivLonger ? 1 : -1, out ScopeMappedValue time)
                        ? this with { SecondsPerDivision = time.NumericValue }
                        : this;

                case VirtualScopeControl.VoltsDivUp or VirtualScopeControl.VoltsDivDown:
                    return ScopeValueMapper.TryGetAdjacentVoltsDivValue(model, this.VoltsPerDivision, control == VirtualScopeControl.VoltsDivUp ? 1 : -1, out ScopeMappedValue volts)
                        ? this with { VoltsPerDivision = volts.NumericValue }
                        : this;

                case VirtualScopeControl.VoltsDivOne or VirtualScopeControl.VoltsDivTwo:
                    return ScopeValueMapper.TryGetSupportedVoltsDivValue(model, control == VirtualScopeControl.VoltsDivOne ? 1.0 : 2.0, out ScopeMappedValue fixedVolts)
                        ? this with { VoltsPerDivision = fixedVolts.NumericValue }
                        : this;

                default:
                    return this;
            }
        }

        // ###########################################################################################
        // A trace's offset in volts drawn at this view's volts per division - the same position in divisions as captured,
        // as the oscilloscope keeps a channel's position when its scale is turned.
        // ###########################################################################################
        public double OffsetFor(VirtualScopeChannelSettings captured) =>
            captured.VoltsPerDivision > 0 ? captured.Offset * this.VoltsPerDivision / captured.VoltsPerDivision : captured.Offset;
    }
}
