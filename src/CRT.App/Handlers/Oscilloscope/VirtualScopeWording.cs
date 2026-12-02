using System;
using System.Collections.Generic;
using System.Globalization;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // EVERY WORD SAID OF THE LIVE SCREEN, A DEEP CAPTURE AND ITS REPLAY in "Capture from oscilloscope pin-by-pin": the settings
    // line, the readings, a capture's steps, and how it is replayed. The settings are spelt as a baseline stores them
    // (BaselineSettingWords: "200us", "500mV", "1.75V").
    // ###########################################################################################
    public static class VirtualScopeWording
    {
        public const string Live = "Live";

        // Why no deep capture came.
        public const string DeepNotOffered = "The oscilloscope's model has no deep capture values CRT can read.";

        public const string ChannelOff = "Channel 1 is switched off on the oscilloscope - switch it on and capture again.";

        public const string DeepNoSession = "The oscilloscope is not connected any more - capture again once it is.";

        public const string NoAnswerInTime = "The oscilloscope did not answer in time";

        // A deep capture's steps.
        public const string DeepStarting = "Setting the oscilloscope";

        public const string DeepWaitingForTrigger = "Waiting for the trigger - keep the probe on the pin";

        // ---- an automatic run ---------------------------------------------------------------------

        public const string StartRun = "Start automatic run";
        public const string StopRun = "Stop automatic run";

        public const string RunAirFirst = "Automatic run: hold the probe in the air";

        public const string RunCaptured = "Captured - lift the probe to accept it and go on";

        public const string RunScopeStopped = "Automatic run: the oscilloscope is stopped - run it again (numpad /) to go on";

        public const string RunDone = "Automatic run: every picked pin is captured and accepted";

        public const string RunNothingToDo = "Every picked pin is accepted already - select the pins to capture, then start the run.";

        // "Automatic run: touch pin <b>3</b> - <b>1Y</b>" - and what to do where a touch cannot be felt (PinReadingWords.ReadsAsTheAir).
        public static string RunTouch(string pin, bool readsAsTheAir) =>
            $"Automatic run: touch {pin}" + (readsAsTheAir ? " and press Enter - a pin near 0 V cannot be told from the air" : string.Empty);

        public const string DeepTriggered = "Triggered - filling the memory, keep the probe on the pin";

        public const string DeepSteady = "Nothing triggers on this pin - keeping its screen";

        // "14k points", "1.4M points", "56M points"
        public static string DepthText(long points) => VirtualScopeWording.Count(points) + " points";

        // "Memory full - you can lift the probe. Reading 0.4 of 1.3 MB - about 5 s left", at the oscilloscope's read speed
        public static string DeepReading(long read, long total, double bytesPerSecond) =>
            $"Memory full - you can lift the probe. Reading {VirtualScopeWording.SizeText(read)} of {VirtualScopeWording.SizeText(total)} - " +
            VirtualScopeWording.ReadTimeText((total - read) / bytesPerSecond, left: true);

        // "0.7 ms at 2 GSa/s, 1.4M points"
        public static string DeepReplayLine(DeepTrace trace) =>
            $"{VirtualScopeWording.DurationText(trace.Count / trace.SampleRate)} at {VirtualScopeWording.SampleRateText(trace.SampleRate)}, " +
            VirtualScopeWording.DepthText(trace.Count);

        // ###########################################################################################
        // The recording with how it is replayed (DeepReplay): "28 ms at 2 GSa/s, 56M points - replaying 250 of its 2,345
        // triggers", or why it stands still and what turns it.
        // ###########################################################################################
        public static string DeepReplayLine(DeepTrace trace, DeepReplayFrames frames, double? triggerLevel) =>
            VirtualScopeWording.DeepReplayLine(trace) + " - " + frames.Still switch
            {
                DeepReplayStill.Plays when frames.Moments.Count < frames.Triggers =>
                    $"replaying {frames.Moments.Count.ToString("N0", CultureInfo.InvariantCulture)} of its {frames.Triggers.ToString("N0", CultureInfo.InvariantCulture)} triggers",
                DeepReplayStill.Plays => frames.Triggers == 1 ? "replaying its one trigger" : $"replaying its {frames.Triggers.ToString("N0", CultureInfo.InvariantCulture)} triggers",
                DeepReplayStill.NothingCrosses =>
                    $"nothing crosses the trigger level of {BaselineSettingWords.TriggerLevel(triggerLevel) ?? "-"}: turn it to replay it",
                DeepReplayStill.WholeOnScreen => "all of it is on the screen: a shorter time per division replays it",
                DeepReplayStill.OutsideRecording => "moved past the recording: drag back toward the trigger, or press \"As captured\"",
                _ => "the trigger level is not known, so it is not replayed",
            };

        // "28 ms", "700 us", "1.4 s", "350 us", "50 ns"
        public static string DurationText(double seconds)
        {
            (double scale, string unit) = seconds >= 1 ? (1, "s") : seconds >= 1e-3 ? (1e-3, "ms") : seconds >= 1e-6 ? (1e-6, "us") : (1e-9, "ns");
            return (seconds / scale).ToString("0.##", CultureInfo.InvariantCulture) + " " + unit;
        }

        // "under a second", "about 7 s", "about 4.7 min" - or, as what is left, "under a second left", "about 5 s left"
        public static string ReadTimeText(double seconds, bool left = false)
        {
            string time = seconds < 1 ? "under a second"
                : seconds < 90 ? $"about {Math.Round(seconds, MidpointRounding.AwayFromZero).ToString("0", CultureInfo.InvariantCulture)} s"
                : $"about {(seconds / 60).ToString("0.#", CultureInfo.InvariantCulture)} min";
            return left ? time + " left" : time;
        }

        // "14k", "1.4M", "56M", "100k"
        internal static string Count(long points) => points >= 1_000_000
            ? (points / 1e6).ToString("0.#", CultureInfo.InvariantCulture) + "M"
            : (points / 1e3).ToString("0.#", CultureInfo.InvariantCulture) + "k";

        // ###########################################################################################
        // How much a capture takes: "1,400 bytes", "68.4 KB", "4.7 MB" (1,024 bytes a KB).
        // ###########################################################################################
        public static string SizeText(long bytes) => bytes switch
        {
            < 10 * 1024 => bytes.ToString("N0", CultureInfo.InvariantCulture) + " bytes",
            < 1024 * 1024 => (bytes / 1024.0).ToString("0.#", CultureInfo.InvariantCulture) + " KB",
            _ => (bytes / (1024.0 * 1024.0)).ToString("0.#", CultureInfo.InvariantCulture) + " MB",
        };

        // While a recording is replayed by other settings than its own: "Replayed at 2ms/div, 1V/div, trigger 0.75V" - null as captured.
        public static string? ReplayedAt(ReplayView view, DeepTrace trace) =>
            view with { TimeOffset = 0 } == ReplayView.Of(trace) with { TimeOffset = 0 }
                ? null
                : $"Replayed at {BaselineSettingWords.TimeDiv(view.SecondsPerDivision) ?? "?"}/div, " +
                  $"{BaselineSettingWords.VoltsDiv(view.VoltsPerDivision) ?? "?"}/div, trigger {BaselineSettingWords.TriggerLevel(view.TriggerLevel) ?? "-"}";

        // ###########################################################################################
        // "200us/div | 2 GSa/s | Trigger CH1 rising 1.75V | triggered"
        // ###########################################################################################
        public static string SettingsLine(VirtualScopeSettings settings)
        {
            var parts = new List<string>
            {
                (BaselineSettingWords.TimeDiv(settings.SecondsPerDivision) ?? ScopeFormatting.FormatTime(settings.SecondsPerDivision)) + "/div",
                VirtualScopeWording.SampleRateText(settings.SampleRate),
            };

            string? level = BaselineSettingWords.TriggerLevel(settings.TriggerLevel);
            parts.Add(level != null && settings.TriggerSource.Length > 0
                ? $"Trigger {VirtualScopeWording.ChannelName(settings.TriggerSource)} {VirtualScopeWording.SlopeWord(settings.TriggerSlope)} {level}"
                : $"Trigger {settings.TriggerMode.ToLowerInvariant()}");
            parts.Add(VirtualScopeWording.StatusWord(settings.TriggerStatus));

            return string.Join(" | ", parts);
        }

        // ###########################################################################################
        // "Max 3.08V   Min -80mV   Vpp 3.16V   Avg 1.5V"
        // ###########################################################################################
        public static string MeasuredLine(TraceMeasurements measured) =>
            $"Max {VirtualScopeWording.Volts(measured.Maximum)}   Min {VirtualScopeWording.Volts(measured.Minimum)}   " +
            $"Vpp {VirtualScopeWording.Volts(measured.PeakToPeak)}   Avg {VirtualScopeWording.Volts(measured.Average)}";

        // ###########################################################################################
        // A measured voltage to three significant digits, as an oscilloscope's own readouts: "3.08V", "-16.7mV", "246mV" -
        // an average over 1400 noisy points has more digits than mean anything.
        // ###########################################################################################
        public static string Volts(double volts)
        {
            double magnitude = Math.Abs(volts);
            if (magnitude < 1e-9)
            {
                return "0V";
            }

            (double scale, string unit) = magnitude >= 1 ? (1, "V") : magnitude >= 1e-3 ? (1e-3, "mV") : (1e-6, "uV");
            double value = volts / scale;
            int decimals = Math.Max(0, 2 - (int)Math.Floor(Math.Log10(Math.Abs(value))));
            return Math.Round(value, decimals, MidpointRounding.AwayFromZero).ToString("0.###", CultureInfo.InvariantCulture) + unit;
        }

        // ###########################################################################################
        // "2 GSa/s", "500 MSa/s", "100 kSa/s"
        // ###########################################################################################
        public static string SampleRateText(double samplesPerSecond)
        {
            (double scale, string unit) = samplesPerSecond >= 1e9 ? (1e9, "GSa/s")
                : samplesPerSecond >= 1e6 ? (1e6, "MSa/s")
                : samplesPerSecond >= 1e3 ? (1e3, "kSa/s")
                : (1, "Sa/s");
            return (samplesPerSecond / scale).ToString("0.###", CultureInfo.InvariantCulture) + " " + unit;
        }

        // Rigol's "CHAN1" is "CH1"; anything else - "EXT", "AC" - as it is.
        private static string ChannelName(string source) =>
            source.StartsWith("CHAN", StringComparison.OrdinalIgnoreCase) ? "CH" + source[4..] : source;

        private static string SlopeWord(string slope) => slope.ToUpperInvariant() switch
        {
            "POS" or "POSITIVE" => "rising",
            "NEG" or "NEGATIVE" => "falling",
            "RFAL" => "rising or falling",
            _ => slope.ToLowerInvariant(),
        };

        private static string StatusWord(string status) => status.ToUpperInvariant() switch
        {
            "TD" => "triggered",
            "WAIT" => "waiting for a trigger",
            "RUN" => "running",
            "AUTO" => "running on its own",
            "STOP" => "stopped",
            _ => status.ToLowerInvariant(),
        };
    }
}
