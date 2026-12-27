using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // HOW FAR A DEEP CAPTURE'S READ IS, BETWEEN ITS STEPS (owner requests, 2026-12-04: "about 6.2 secs left ... including showing e.g. "0.4
    // secs left"", said as "Reading 1.3 MB; about 4.4 secs left" - VirtualScopeWording.DeepReading): the memory comes in a few large reads,
    // so what was read and what is left is worked out from the read speed for every moment in between, ten times a second (DeepReadTicker) -
    // the speed measured from the reads themselves once a quarter of a second of them is in, the model's own until then. What it says never
    // goes back: a read reported behind the estimate holds it where it was.
    // ###########################################################################################
    public sealed class DeepReadCountdown(double bytesPerSecond)
    {
        // So long the reads must have taken before their speed is believed.
        public static readonly TimeSpan MeasuredAfter = TimeSpan.FromSeconds(0.25);

        private readonly double thisModelSpeed = bytesPerSecond > 0 && double.IsFinite(bytesPerSecond) ? bytesPerSecond : 1;
        private long thisFirstRead;
        private TimeSpan thisFirstAt;
        private bool thisHasStarted;
        private long thisRead;
        private long thisTotal;
        private TimeSpan thisAt;
        private double thisShown;

        // The speed it counts by: measured, once it can be, else the model's.
        public double BytesPerSecond
        {
            get
            {
                double seconds = (this.thisAt - this.thisFirstAt).TotalSeconds;
                return this.thisHasStarted && this.thisAt - this.thisFirstAt >= MeasuredAfter && this.thisRead > this.thisFirstRead
                    ? (this.thisRead - this.thisFirstRead) / seconds
                    : this.thisModelSpeed;
            }
        }

        // ###########################################################################################
        // `read` of `total` bytes read at `at`.
        // ###########################################################################################
        public void Reported(long read, long total, TimeSpan at)
        {
            if (!this.thisHasStarted)
            {
                this.thisHasStarted = true;
                this.thisFirstRead = read;
                this.thisFirstAt = at;
            }

            this.thisRead = read;
            this.thisTotal = Math.Max(total, read);
            this.thisAt = at;
        }

        // ###########################################################################################
        // At `now`: what is read by then, of all of it, and the seconds left - nothing before a read is reported.
        // ###########################################################################################
        public (long Read, long Total, double SecondsLeft)? At(TimeSpan now)
        {
            if (!this.thisHasStarted)
            {
                return null;
            }

            double speed = this.BytesPerSecond;
            double estimate = this.thisRead + speed * Math.Max(0, (now - this.thisAt).TotalSeconds);
            this.thisShown = Math.Clamp(Math.Max(this.thisShown, estimate), this.thisRead, this.thisTotal);

            return ((long)this.thisShown, this.thisTotal, (this.thisTotal - this.thisShown) / speed);
        }
    }
}
