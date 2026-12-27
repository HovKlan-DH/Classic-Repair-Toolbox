using System;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // WHERE A MARKER DRAGGED ON THE LIVE SCREEN IS DRAWN (owner request, 2026-12-02: the trigger level moved "up/down while live view runs"): where
    // it is dragged to at once - the oscilloscope takes each step a moment later, and its settings are read back after that - and let
    // go of there until the oscilloscope says that value too - as near as it sets it - or AtMost has passed: it may have refused it.
    // ###########################################################################################
    public sealed class DraggedMarker
    {
        public static readonly TimeSpan AtMost = TimeSpan.FromSeconds(2);

        private double? thisValue;
        private double thisWithin;
        private TimeSpan? thisLetGoAt;

        public bool IsDragged => this.thisValue is not null && this.thisLetGoAt is null;

        // `within`: so near it is that value - less than a step.
        public void DragTo(double value, double within)
        {
            this.thisValue = value;
            this.thisWithin = within;
            this.thisLetGoAt = null;
        }

        public void LetGo(TimeSpan now)
        {
            if (this.IsDragged)
            {
                this.thisLetGoAt = now;
            }
        }

        // The value to draw it at, the oscilloscope saying `actual`.
        public double? Shown(double? actual, TimeSpan now)
        {
            if (this.thisLetGoAt is { } since &&
                (now - since > AtMost || (actual is double said && this.thisValue is double held && Math.Abs(said - held) <= this.thisWithin)))
            {
                this.thisValue = null;
                this.thisLetGoAt = null;
            }

            return this.thisValue ?? actual;
        }
    }
}
