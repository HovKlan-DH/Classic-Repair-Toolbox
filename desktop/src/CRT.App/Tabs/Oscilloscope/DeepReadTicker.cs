using System;
using System.Diagnostics;
using Avalonia.Threading;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // A DEEP CAPTURE'S STEPS SAID AS THEY COME, ITS READ COUNTED DOWN TEN TIMES A SECOND (owner request, 2026-12-04: "about 6.2 secs left ...
    // including showing e.g. "0.4 secs left""): the words of a step (VirtualScopeWording.DeepStep), and while the memory is read what
    // DeepReadCountdown works out for every tenth of a second between its reads. "Capture from oscilloscope pin-by-pin" and the component
    // info window each hold one per capture.
    // ###########################################################################################
    internal sealed class DeepReadTicker : IDisposable
    {
        public static readonly TimeSpan Every = TimeSpan.FromMilliseconds(100);

        private readonly DeepReadCountdown thisCountdown;
        private readonly Action<string> thisShow;
        private readonly Stopwatch thisClock = Stopwatch.StartNew();
        private readonly DispatcherTimer thisTimer;

        public DeepReadTicker(double bytesPerSecond, Action<string> show)
        {
            this.thisCountdown = new DeepReadCountdown(bytesPerSecond);
            this.thisShow = show;
            this.thisTimer = new DispatcherTimer(Every, DispatcherPriority.Background, (_, _) => this.SayRead());
        }

        // ###########################################################################################
        // A step of the capture: a read is counted down from here, anything else stops it. What to say of it now.
        // ###########################################################################################
        public string Said(DeepCaptureProgress step, double bytesPerSecond)
        {
            ArgumentNullException.ThrowIfNull(step);

            if (step.Stage != DeepCaptureStage.Reading || step.Total <= 0)
            {
                this.thisTimer.Stop();
                return VirtualScopeWording.DeepStep(step, bytesPerSecond);
            }

            this.thisCountdown.Reported(step.Read, step.Total, this.thisClock.Elapsed);
            this.thisTimer.Start();
            return this.ReadNow();
        }

        public void Stop() => this.thisTimer.Stop();

        public void Dispose() => this.thisTimer.Stop();

        private void SayRead() => this.thisShow(this.ReadNow());

        private string ReadNow() =>
            this.thisCountdown.At(this.thisClock.Elapsed) is var (read, total, left)
                ? VirtualScopeWording.DeepReading(read, total, left)
                : VirtualScopeWording.DeepFetching;
    }
}
