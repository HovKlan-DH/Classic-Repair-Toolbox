using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE SOUNDS OF CAPTURING WITH THE EYES ON THE BOARD - three (owner request, 2026-12-02: "simplify the tones/beeps ... That's it";
    // seven until then), and a fourth for a pin to be captured again (owner request, 2026-12-08: "I probably need to get another distinct
    // sound for that, so I know I need to repeat the same pin"):
    //   - Felt: ONE SHORT beep - the probe is felt on the pin, hold it there; of a capture Enter asked for, as it triggers;
    //   - Lift: TWO HIGHER beeps - captured, the probe may be lifted;
    //   - Ready: ONE LONG beep - processed, and ready for the next pin;
    //   - Again: THREE FALLING tones - the pin's pattern is longer than the capture held: touch the SAME pin again, captured longer.
    // ###########################################################################################
    public enum CaptureBeep
    {
        Felt,
        Lift,
        Ready,
        Again,
    }

    // ###########################################################################################
    // The sounds made: the PC's beep, Windows' alone for now (Console.Beep), elsewhere silent. Off the caller's thread, as a beep
    // blocks while it sounds, and one after the other with the voice's sayings (InTurn). With "Say the pins out loud" the long beep is a
    // pin said instead (CaptureVoice), the round's end "Done" - Felt, Lift and Again are heard either way.
    // ###########################################################################################
    public static class CaptureBeeps
    {
        // *** TO TWEAK: each sound's pitch in Hz (37 to 32767) and length in milliseconds. ***
        private const int FeltHz = 1000;
        private const int FeltMilliseconds = 100;

        private const int LiftHz = 2000;
        private const int LiftMilliseconds = 100;
        private const int LiftPauseMilliseconds = 60;

        private const int ReadyHz = 1000;
        private const int ReadyMilliseconds = 1000;

        private const int AgainFirstHz = 1600;
        private const int AgainSecondHz = 1200;
        private const int AgainThirdHz = 800;
        private const int AgainMilliseconds = 150;
        private const int AgainPauseMilliseconds = 50;

        // The sounds asked for, each after the one before it (InTurn).
        private static readonly Lock InTurnGate = new();
        private static Task _inTurn = Task.CompletedTask;

        // What a deep capture's step sounds, if anything - its trigger once (the DS2202A says "TD" and takes it back).
        public static CaptureBeep? Of(DeepCaptureStage stage, bool triggerHeard) => stage switch
        {
            DeepCaptureStage.Triggered when !triggerHeard => CaptureBeep.Felt,
            DeepCaptureStage.Full or DeepCaptureStage.Steady => CaptureBeep.Lift,
            _ => null,
        };

        // Whether the long beep is heard as the probe is seen in the air: always, but with "ENTER to start capture", where it is heard only
        // once a capture is in (owner request, 2026-12-04: "it should only beep when I have pressed ENTER _and_ it detects a trigger
        // point") - not as the run starts, nor as a pin is picked or the probe slips.
        public static bool IsReadyHeard(bool enterToCapture, bool afterCapture) => !enterToCapture || afterCapture;

        // Frequency and length of each tone; a frequency of 0 is a pause.
        internal static IReadOnlyList<(int Frequency, int Milliseconds)> TonesOf(CaptureBeep beep) => beep switch
        {
            CaptureBeep.Felt => [(FeltHz, FeltMilliseconds)],
            CaptureBeep.Lift => [(LiftHz, LiftMilliseconds), (0, LiftPauseMilliseconds), (LiftHz, LiftMilliseconds)],
            CaptureBeep.Again =>
            [
                (AgainFirstHz, AgainMilliseconds), (0, AgainPauseMilliseconds),
                (AgainSecondHz, AgainMilliseconds), (0, AgainPauseMilliseconds),
                (AgainThirdHz, AgainMilliseconds),
            ],
            _ => [(ReadyHz, ReadyMilliseconds)],
        };

        public static void Sound(CaptureBeep beep)
        {
            if (!OperatingSystem.IsWindows())
            {
                return;
            }

            CaptureBeeps.InTurn(() =>
            {
                if (!OperatingSystem.IsWindows())
                {
                    return;
                }

                foreach ((int frequency, int milliseconds) in TonesOf(beep))
                {
                    if (frequency == 0)
                    {
                        Thread.Sleep(milliseconds);
                    }
                    else
                    {
                        Console.Beep(frequency, milliseconds);
                    }
                }
            });
        }

        // ###########################################################################################
        // EVERY SOUND IN TURN, THE OLDEST FIRST - a tone and a saying (CaptureVoice) never at once, and never one before a sound asked
        // for earlier: the Again tones and "Redo pin 14" are asked for together. Off the caller's thread, as a sound blocks while it plays.
        // ###########################################################################################
        internal static void InTurn(Action play)
        {
            lock (InTurnGate)
            {
                _inTurn = _inTurn.ContinueWith(_ => CaptureBeeps.Play(play), CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
            }
        }

        private static void Play(Action play)
        {
            try
            {
                play();
            }
            catch (Exception ex)
            {
                // No sound device, or a session without one: the window still says it.
                Logger.Info($"Deep capture: no sound - [{ex.Message}]");
            }
        }
    }
}
