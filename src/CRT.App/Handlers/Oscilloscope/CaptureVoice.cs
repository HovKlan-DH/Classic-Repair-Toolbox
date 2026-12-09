using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Threading;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // What a round says out loud, its words as written and the clips that say them.
    // ###########################################################################################
    public sealed record CaptureSaying(string Words, IReadOnlyList<string> Clips);

    // ###########################################################################################
    // WHAT A ROUND OF "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" SAYS OUT LOUD (owner requests, 2026-12-08: "I am 100% focussed on the probe
    // and the IC ... can we then somehow use a speech engine to say the number I need to probe next?", "it could also e.g. simply state
    // "Redo" or alike, if I need to do the pin again", "have a good quality and clear voice"):
    //   - the next pin to probe, "Pin 14" - in place of the long beep;
    //   - the same pin again, "Redo pin 14" - a slip, or a pattern longer than the capture held (with the Again tones);
    //   - "Done" - the round over, or a capture of its own taken.
    // The clips were spoken ONCE by Kokoro-82M's "af_heart" voice and ship in CRT (Assets/Voice/Capture voice.zip, made by
    // make-capture-voice.py beside it) - CRT runs no speech engine. Played on Windows alone, as the beeps are (winmm's PlaySound), in turn
    // with them (CaptureBeeps.InTurn); a saying a newer one was asked after before it began is left unsaid, so the pins never queue up.
    // ###########################################################################################
    public static class CaptureVoice
    {
        // The highest pin said: QFP-208, the largest case ComponentVocabulary names. A pin past it, or named rather than numbered ("A1"),
        // has no clip - the long beep stands for it.
        public const int HighestPin = 208;

        // The clips, as CRT.App.csproj embeds them.
        internal const string ResourceName = "CRT.CaptureVoice.zip";

        internal const string RedoClip = "Redo.wav";

        internal const string DoneClip = "Done.wav";

        // The sayings asked for - one asked after another began waiting leaves the other unsaid.
        private static long _asked;

        public static CaptureSaying Done { get; } = new("Done", [DoneClip]);

        // The clip saying pin `number`.
        internal static string ClipOf(int number) => string.Create(CultureInfo.InvariantCulture, $"Pin {number}.wav");

        // The number of the pin `pin` names, when there is a clip of it - "2 [64K]" is pin 2 (ComponentVocabulary.PinNumberOf).
        private static int? SaidNumberOf(string? pin) => ComponentVocabulary.PinNumberOf(pin) is int number and >= 1 and <= HighestPin ? number : null;

        // "Pin 14" - null for a pin with no clip.
        public static CaptureSaying? NextPin(string? pin) =>
            SaidNumberOf(pin) is int number
                ? new CaptureSaying(string.Create(CultureInfo.InvariantCulture, $"Pin {number}"), [ClipOf(number)])
                : null;

        // "Redo pin 14" - "Redo" alone for a pin with no clip.
        public static CaptureSaying Redo(string? pin) =>
            SaidNumberOf(pin) is int number
                ? new CaptureSaying(string.Create(CultureInfo.InvariantCulture, $"Redo pin {number}"), [RedoClip, ClipOf(number)])
                : new CaptureSaying("Redo", [RedoClip]);

        // Every clip there should be: each pin's, "Redo" and "Done".
        internal static IReadOnlyList<string> AllClips() =>
            [.. Enumerable.Range(1, HighestPin).Select(ClipOf), RedoClip, DoneClip];

        // ###########################################################################################
        // `saying` said, after every sound asked for before it - nothing where CRT plays no sound.
        // ###########################################################################################
        public static void Say(CaptureSaying saying)
        {
            ArgumentNullException.ThrowIfNull(saying);

            if (!OperatingSystem.IsWindows())
            {
                return;
            }

            long mine = Interlocked.Increment(ref _asked);

            CaptureBeeps.InTurn(() =>
            {
                if (!OperatingSystem.IsWindows() || Interlocked.Read(ref _asked) != mine)
                {
                    return;
                }

                foreach (string clip in saying.Clips)
                {
                    if (ClipBytes(clip) is { } wav)
                    {
                        WindowsSound.Play(wav);
                    }
                    else
                    {
                        Logger.Warning($"Deep capture: no clip [{clip}] to say [{saying.Words}]");
                    }
                }
            });
        }

        // ###########################################################################################
        // A clip's WAV, read from the clips CRT carries - null for one it does not hold.
        // ###########################################################################################
        internal static byte[]? ClipBytes(string name)
        {
            using Stream? resource = typeof(CaptureVoice).Assembly.GetManifestResourceStream(ResourceName);

            if (resource is null)
            {
                return null;
            }

            using var archive = new ZipArchive(resource, ZipArchiveMode.Read);

            if (archive.GetEntry(name) is not { } entry)
            {
                return null;
            }

            using Stream data = entry.Open();
            using var copy = new MemoryStream();
            data.CopyTo(copy);
            return copy.ToArray();
        }

        // The names of the clips CRT carries.
        internal static IReadOnlyList<string> ClipNames()
        {
            using Stream? resource = typeof(CaptureVoice).Assembly.GetManifestResourceStream(ResourceName);

            if (resource is null)
            {
                return [];
            }

            using var archive = new ZipArchive(resource, ZipArchiveMode.Read);
            return archive.Entries.Select(entry => entry.FullName).ToList();
        }

        // ###########################################################################################
        // Windows: a WAV in memory played by winmm, waiting until it has sounded (SND_SYNC) - CaptureBeeps.InTurn's thread, never the window's.
        // ###########################################################################################
        [SupportedOSPlatform("windows")]
        private static class WindowsSound
        {
            private const uint SoundSync = 0x0000;
            private const uint SoundNoDefault = 0x0002;
            private const uint SoundMemory = 0x0004;

            [DllImport("winmm.dll", EntryPoint = "PlaySoundW")]
            [return: MarshalAs(UnmanagedType.Bool)]
            private static extern bool PlaySound(byte[] sound, IntPtr module, uint flags);

            internal static void Play(byte[] wav)
            {
                if (!PlaySound(wav, IntPtr.Zero, SoundMemory | SoundSync | SoundNoDefault))
                {
                    Logger.Info("Deep capture: no sound device to say it on");
                }
            }
        }
    }
}
