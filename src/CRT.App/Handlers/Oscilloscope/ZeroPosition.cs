using System;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHERE 0 V STANDS ON THE SCREEN, moved step by step (owner requests, 2026-12-02: "set the vertical position of "0V"" and "should
    // actually step 1V at a time"; 2026-12-04: "I would like to control this in intervals of 0.5V instead of 1V"): a channel's offset in
    // volts, to the next half volt - or multiple of a division where that is less, as at 100 mV a division half a volt is half the screen.
    // The oscilloscope's own (VirtualScopeReader) and a replay's (ReplayView) by one rule.
    //
    // AND WHERE AN AUTOMATIC RUN STARTS IT (owner request, 2026-12-04: "the 0V position should default to whatever the previous measurement
    // was, and if no number for that, then it should be -3V as default"): where the previous baseline's picture puts it, a recording
    // (OfRecording) - else RunDefaultVolts.
    // ###########################################################################################
    public static class ZeroPosition
    {
        public const double StepVolts = 0.5;

        // How far from the middle of the screen it goes, in divisions.
        public const double MostDivisions = 16;

        // Where a run starts it with no previous measurement to go by: under the middle, room for a 5 V logic level at 1 V a division.
        public const double RunDefaultVolts = -3;

        // `volts` as far as it may go at `voltsPerDivision` - null with no scale, where nothing may be worked out (VirtualScopeReader).
        public static double? Within(double volts, double voltsPerDivision)
        {
            if (!(voltsPerDivision > 0) || !double.IsFinite(volts))
            {
                return null;
            }

            double most = MostDivisions * voltsPerDivision;
            return Math.Clamp(volts, -most, most);
        }

        // ###########################################################################################
        // Where a recording's picture puts 0 V, in volts from the middle: as captured, or by the view set as its thumbnail - the position
        // in divisions kept at that view's volts per division, and moved from there (ReplayView.OffsetFor).
        // ###########################################################################################
        public static double OfRecording(OscilloscopeRecordingHeader header, string? thumbnailView)
        {
            ArgumentNullException.ThrowIfNull(header);

            if (RecordingView.TryRead(thumbnailView) is not { VoltsPerDivision: > 0 } view)
            {
                return header.ChannelOffset;
            }

            double kept = header.VoltsPerDivision > 0 ? header.ChannelOffset * view.VoltsPerDivision / header.VoltsPerDivision : header.ChannelOffset;
            return kept + view.ZeroDivisions * view.VoltsPerDivision;
        }

        public static double StepAt(double voltsPerDivision) =>
            voltsPerDivision > 0 ? Math.Min(StepVolts, voltsPerDivision) : StepVolts;

        // The offset `steps` up from `offset`, less than 0 down.
        public static double Moved(double offset, double voltsPerDivision, int steps)
        {
            if (!(voltsPerDivision > 0) || !double.IsFinite(offset) || steps == 0)
            {
                return offset;
            }

            double step = ZeroPosition.StepAt(voltsPerDivision);
            double at = offset / step;

            // From between two multiples the next one that way is the first step, as the trigger level goes.
            double from = Math.Abs(at - Math.Round(at)) < 1e-6 ? Math.Round(at) : steps > 0 ? Math.Floor(at) : Math.Ceiling(at);
            double most = MostDivisions * voltsPerDivision;

            return Math.Clamp((from + steps) * step, -most, most);
        }
    }
}
