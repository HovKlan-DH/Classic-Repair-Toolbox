using System;
using System.Threading;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE SOUNDS OF CAPTURING WITH THE EYES ON THE BOARD:
    //   - Started: one tone as a capture triggered and began (owner request, 2026-11-30: "please beep when it starts capturing, as
    //     this is a confirmation it works and that I now should hold my probe steady");
    //   - Done: two rising tones as the memory is full - the probe may be lifted;
    //   - and an automatic run's: Ready, a short tick - the next pin may be touched; Finished, three rising - every picked pin is
    //     done; Stopped, one low and long - the run stopped, the screen says why.
    // ###########################################################################################
    public enum CaptureBeep
    {
        Started,
        Done,
        Ready,
        Finished,
        Stopped,
    }

    // ###########################################################################################
    // The sounds made: the PC's beep, Windows' alone for now (Console.Beep), elsewhere silent. Off the caller's thread, as a beep
    // blocks while it sounds, and one after the other: a capture that fills at once sounds its start and its end back to back.
    // ###########################################################################################
    public static class CaptureBeeps
    {
        private static readonly Lock InTurn = new();

        public static void Sound(CaptureBeep beep)
        {
            (int Frequency, int Milliseconds)[] tones = beep switch
            {
                CaptureBeep.Started => [(1200, 150)],
                CaptureBeep.Done => [(1000, 120), (1500, 220)],
                CaptureBeep.Ready => [(2000, 70)],
                CaptureBeep.Finished => [(1000, 120), (1300, 120), (1700, 300)],
                _ => [(400, 500)],
            };

            _ = Task.Run(() =>
            {
                if (!OperatingSystem.IsWindows())
                {
                    return;
                }

                try
                {
                    lock (InTurn)
                    {
                        foreach ((int frequency, int milliseconds) in tones)
                        {
                            Console.Beep(frequency, milliseconds);
                        }
                    }
                }
                catch (Exception ex)
                {
                    // No sound device, or a session without one: the window still says it.
                    Logger.Info($"Deep capture: no beep - [{ex.Message}]");
                }
            });
        }
    }
}
