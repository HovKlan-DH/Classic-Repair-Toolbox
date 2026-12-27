using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // EVERY WORD SAID OF THE LIVE SCREEN, A DEEP CAPTURE AND ITS REPLAY in "Capture from oscilloscope pin-by-pin" and an oscilloscope
    // collection: the settings
    // line, the readings, a capture's steps, and how it is replayed. The settings are spelt as a baseline stores them
    // (BaselineSettingWords: "200us", "500mV", "1.75V").
    // ###########################################################################################
    public static class VirtualScopeWording
    {
        // What is so little under a unit is that unit.
        private const double AHair = 1 - 1e-9;

        // What the 0 V flag left of the screen says (VirtualScopeGeometry.ZeroFlag) - and the collection page's replay (CollectionReplay.js).
        public const string ZeroFlag = "0V";

        // Why no deep capture came.
        public const string DeepNotOffered = "The oscilloscope's model has no deep capture values CRT can read.";

        public const string ChannelOff = "Channel 1 is switched off on the oscilloscope - switch it on and capture again.";

        public const string DeepNoSession = "The oscilloscope is not connected any more - capture again once it is.";

        public const string NoAnswerInTime = "The oscilloscope did not answer in time";

        // A deep capture's steps.
        public const string DeepStarting = "Setting the oscilloscope";

        public const string DeepWaitingForTrigger = "Waiting for the trigger - keep the probe on the pin";

        // ---- going round the pins ------------------------------------------------------------------

        // The virtual oscilloscope's window - every capture's (owner request, 2026-12-05: "the controlling should only happen in the
        // "virtual oscilloscope" window").
        public static string RunWindowTitle(string component) => $"Virtual oscilloscope - {component}";

        public const string Capture = "Capture";

        // What that window says with no round of captures going and nothing to say of one.
        public const string RunIdle = $"Probe the pin shown and press Enter or \"{Capture}\"";

        // Capturing into a collection, from the component info window (owner request, 2026-12-06) - as often as wanted, each kept.
        public const string CollectionIdle = $"Probe the pin and press Enter or \"{Capture}\" - each capture is added to the collection";

        // Where the virtual oscilloscope has no live screen to show - a model with no deep capture values - and nothing is captured yet.
        public const string NoLiveScreen = $"No live screen for this oscilloscope - Enter or \"{Capture}\" takes its screen as a picture";

        public const string ShowLive = "Show live";
        public const string ShowCapture = "Show capture";

        public const string RunHeldForCapture = $"It waits while a capture is shown - press \"{ShowLive}\", or Right for the next pin, to go on";

        // The pin's current and active baseline replayed on the screen, its picture clicked (owner report, 2026-12-04).
        public const string RunHeldForBaseline =
            $"It waits while the current and active baseline is replayed - press \"{ShowLive}\", or Right for the next pin, to go on";

        public const string RunAirFirst = "Hold the probe in the air";

        public const string RunHold = "Hold the probe still";

        public const string RunScopeStopped = "The oscilloscope is stopped - run it again to go on";

        public const string RunScopeGone = "The oscilloscope is not connected - capturing goes on once it is";

        public const string RunDone = "Every pin is captured";

        // "Touch pin <b>3</b> - <b>1Y</b>" - and of a pin a touch may not be felt on (PinReadingWords.ReadsAsTheAir), that it is captured
        // by itself; with "ENTER to start each capture", that Enter captures it.
        public static string RunTouch(string pin, bool readsAsTheAir, bool enterToCapture) =>
            $"Touch {pin}" +
            (enterToCapture ? " - Enter captures it" : readsAsTheAir ? $" - captured by itself after {AutomaticAtGroundSeconds} seconds" : string.Empty);

        // With "ENTER to start each capture", the probe on the pin: "On pin <b>3</b> - <b>1Y</b> - set the oscilloscope if needed, Enter captures it"
        public static string RunEnter(string pin) => $"On {pin} - set the oscilloscope as needed, Enter captures it";

        // ###########################################################################################
        // Where there is no live screen to feel the probe by - a model with no deep capture values - each pin of a round waits for Enter:
        // "Probe pin <b>3</b> - <b>1Y</b> and press Enter or "Capture"".
        // ###########################################################################################
        public static string RunProbe(string pin) => $"Probe {pin} and press Enter or \"{Capture}\"";

        public const int AutomaticAtGroundSeconds = 6;

        // "The probe slipped - touch pin <b>3</b> - <b>1Y</b> again"
        public static string RunSlipped(string pin) => $"The probe slipped - touch {pin} again";

        // ###########################################################################################
        // A pin's pattern longer than its capture held, captured again at a longer time per division (AutomaticView, CaptureBeep.Again):
        // "Its pattern is longer than the capture - touch pin <b>3</b> - <b>1Y</b> again, captured at <b>5ms</b> a division"
        // ###########################################################################################
        public static string RunLonger(string pin, string timeDiv) =>
            $"Its pattern is longer than the capture - touch {pin} again, captured at <b>{timeDiv}</b> a division";

        // ###########################################################################################
        // A steady pin looked at again, longer, for what it does now and then (AutomaticView.IsSteady; owner decision, 2026-12-10):
        // "It reads steady - touch pin <b>1</b> - <b>CAP1A</b> again, to look at <b>20ms</b> a division for what it does now and then"
        // ###########################################################################################
        public static string RunSteadyLonger(string pin, string timeDiv) =>
            $"It reads steady - touch {pin} again, to look at <b>{timeDiv}</b> a division for what it does now and then";

        // A pin not busy as it is touched, looked at on the oscilloscope's own screen at the longest first (LiveScout; owner question,
        // 2026-12-11): "Hold the probe still - a quick look at <b>20ms</b> a division first".
        public static string RunQuickLook(string timeDiv) => $"{RunHold} - a quick look at <b>{timeDiv}</b> a division first";

        // A pin whose screen is cut off at an end of the oscilloscope's converter - a 12 V pin at 1 V a division - the volts raised for it
        // first, on the same touch (ScreenClipping; owner report, 2026-12-11): "Hold the probe still - the pin reads past the screen, so
        // <b>2V</b> a division first".
        public static string RunWidening(string voltsDiv) => $"{RunHold} - the pin reads past the screen, so <b>{voltsDiv}</b> a division first";

        // A pin whose live screens show it doing something slower than a detail capture holds a few of, captured at once at the time
        // per division that shows them (LiveScout; owner request, 2026-12-11): "Hold the probe still - captured at <b>5ms</b> a division,
        // as its live screen asks".
        public static string RunLongAtOnce(string timeDiv) => $"{RunHold} - captured at <b>{timeDiv}</b> a division, as its live screen asks";

        // ###########################################################################################
        // A pin captured long at once for what one screen of its look showed, that reads steady after all, captured again at the detail
        // time per division, for its detail (LiveScout): "It reads steady after all - touch pin <b>5</b> - <b>CTRL B</b> again, captured at <b>50us</b> a division for
        // its detail"
        // ###########################################################################################
        public static string RunSteadyShorter(string pin, string timeDiv) =>
            $"It reads steady after all - touch {pin} again, captured at <b>{timeDiv}</b> a division for its detail";

        public const string DeepTriggered = "Triggered - filling the memory, keep the probe on the pin";

        public const string DeepSteady = "Nothing triggers on this pin - keeping its screen";

        // What a deep capture is doing, `bytesPerSecond` the oscilloscope's read speed.
        public static string DeepStep(DeepCaptureProgress step, double bytesPerSecond)
        {
            ArgumentNullException.ThrowIfNull(step);

            return step.Stage switch
            {
                DeepCaptureStage.Waiting => DeepWaitingForTrigger,
                DeepCaptureStage.Triggered => DeepTriggered,
                DeepCaptureStage.Steady => DeepSteady,
                _ => VirtualScopeWording.DeepReading(step.Read, step.Total, (step.Total - step.Read) / (bytesPerSecond > 0 ? bytesPerSecond : 1)),
            };
        }

        // "14k points", "1.4M points", "56M points"
        public static string DepthText(long points) => VirtualScopeWording.Count(points) + " points";

        public const string DeepFetching = "Oscilloscope memory being fetched";

        // ###########################################################################################
        // "Oscilloscope memory being fetched: Reading 1.3 MB; about 4.4 secs left", to a tenth of a second (owner requests, 2026-12-04:
        // "including showing e.g. "0.4 secs left"", then that very line - "Reading 123 KB of 1.3 MB - about 6.2 secs left" for some hours, and
        // "Memory full - you can lift the probe. ... about 6 s left" before), counted down between the reads (DeepReadCountdown); before it
        // knows how much, the first half alone. What was read already says only whether it is almost done.
        // ###########################################################################################
        public static string DeepReading(long read, long total, double secondsLeft) =>
            total <= 0
                ? DeepFetching
                : $"{DeepFetching}: Reading {VirtualScopeWording.SizeText(total)}; " +
                  (read >= total || secondsLeft < 0.05
                      ? "almost done"
                      : $"about {secondsLeft.ToString("0.0", CultureInfo.InvariantCulture)} secs left");

        // "0.7 ms at 2 GSa/s, 1.4M points"
        public static string DeepReplayLine(DeepTrace trace) =>
            $"{VirtualScopeWording.DurationText(trace.Count / trace.SampleRate)} at {VirtualScopeWording.SampleRateText(trace.SampleRate)}, " +
            VirtualScopeWording.DepthText(trace.Count);

        // ###########################################################################################
        // The recording with how it is replayed (DeepReplay): "28 ms at 2 GSa/s, 56M points - replaying 250 of its 2,345
        // triggers", or why it stands still and what turns it.
        // ###########################################################################################
        public static string DeepReplayLine(DeepTrace trace, DeepReplayFrames frames, ReplayView view) =>
            VirtualScopeWording.DeepReplayLine(trace) + " - " + frames.Still switch
            {
                DeepReplayStill.Plays when frames.Moments.Count < frames.Triggers =>
                    $"replaying {frames.Moments.Count.ToString("N0", CultureInfo.InvariantCulture)} of its {frames.Triggers.ToString("N0", CultureInfo.InvariantCulture)} triggers",
                DeepReplayStill.Plays => frames.Triggers == 1 ? "replaying its one trigger" : $"replaying its {frames.Triggers.ToString("N0", CultureInfo.InvariantCulture)} triggers",
                DeepReplayStill.NothingCrosses =>
                    $"nothing crosses the trigger level of {BaselineSettingWords.TriggerLevel(view.TriggerLevel) ?? "-"}: turn it to replay it",
                DeepReplayStill.NoSuchPulse when view.Pulse is { } pulse =>
                    $"no {(pulse.High ? "high" : "low")} pulse is {(pulse.Longer ? "longer" : "shorter")} than {VirtualScopeWording.PulseWidth(pulse.Seconds)}",
                DeepReplayStill.WholeOnScreen => "all of it is on the screen: a shorter time per division replays it",
                DeepReplayStill.TooNearTheEnds => "no trigger has a whole screen of it round it: a shorter time per division replays it",
                _ => "the trigger level is not known, so it is not replayed",
            };

        // "28 ms", "1.4 s", "350 µs", "50 ns"
        public static string DurationText(double seconds)
        {
            (double scale, string unit) = seconds >= 1 ? (1, "s") : seconds >= 1e-3 ? (1e-3, "ms") : seconds >= 1e-6 ? (1e-6, MicroSign.Sign + "s") : (1e-9, "ns");
            return (seconds / scale).ToString("0.##", CultureInfo.InvariantCulture) + " " + unit;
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

        // A time per division to three digits, as one set fine on the oscilloscope has more: "200µs", "1.25µs" - "-" for none.
        public static string TimeDiv(double? secondsPerDivision) =>
            MicroSign.Shown(BaselineSettingWords.TimeDiv(secondsPerDivision is double seconds and > 0 ? VirtualScopeWording.ToThreeDigits(seconds) : null) ?? "-");

        internal static double ToThreeDigits(double value)
        {
            double digit = Math.Pow(10, Math.Floor(Math.Log10(value)) - 2);
            return Math.Round(value / digit, MidpointRounding.AwayFromZero) * digit;
        }

        // ---- the line at the pointer --------------------------------------------------------------

        // What the mouse does on a replay - Shift and a drag select a part of its time (owner request, 2026-12-04).
        public const string ReplayHint = "Scroll to zoom, drag to move, Shift+drag to select, click to pause or play";

        // ###########################################################################################
        // A deep capture whose recording is not on this computer, shown as its picture as data has it, locked (owner request, 2026-12-08:
        // "it should not be possible to change T/DIV etc. in this case, as it does not have more data to show"; RecordingScreen): the line
        // under its screen, and why nothing turns.
        // ###########################################################################################
        public const string StillLine = "Its recording is not on this computer - this is its screen as its picture shows it";

        public const string StillHint =
            "Nothing can be turned or replayed without the recording - \"Download oscilloscope recordings\" on the \"Configuration\" tab downloads it";

        // Where 0 V stands, in volts from the middle of the screen, as an oscilloscope says its position: "-2.5V", "0V" - "-" where that is
        // not known.
        public static string ZeroText(double? volts) =>
            volts is double value && double.IsFinite(value)
                ? (Math.Round(value, 2, MidpointRounding.AwayFromZero) is var rounded && rounded == 0 ? 0 : rounded).ToString("0.##", CultureInfo.InvariantCulture) + "V"
                : "-";

        // ###########################################################################################
        // A moment as finely as the crosshair stands (ScopeSnap) - a fiftieth of a division or so: "350µs", "-7.00µs", "3.25µs".
        // ###########################################################################################
        public static string MomentText(double seconds, double secondsPerDivision)
        {
            double magnitude = Math.Max(Math.Abs(seconds), secondsPerDivision);
            (double scale, string unit) = magnitude >= AHair ? (1, "s") : magnitude >= 1e-3 * AHair ? (1e-3, "ms") : magnitude >= 1e-6 * AHair ? (1e-6, MicroSign.Sign + "s") : (1e-9, "ns");
            int decimals = ScopeSnap.DigitsOf(ScopeSnap.PointerSecondsStep(secondsPerDivision) / scale);
            double value = Math.Round(seconds / scale, decimals, MidpointRounding.AwayFromZero);

            return (value == 0 ? 0 : value).ToString("F" + decimals.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) + unit;
        }

        // ###########################################################################################
        // What the crosshair's box says, name and value (owner request, 2026-12-03) - "-" outside the recording,
        // so that its lines are always there.
        // ###########################################################################################
        public static IReadOnlyList<(string Name, string Value)> CursorLines(ReplayCursor cursor, double secondsPerDivision)
        {
            string Said(Func<CursorReading, double> of) => cursor.Reading is null ? "-" : VirtualScopeWording.Volts(of(cursor.Reading));

            return
            [
                ("Time", VirtualScopeWording.MomentText(cursor.Seconds, secondsPerDivision)),
                ("Vpp", Said(of => of.PeakToPeak)),
                ("Vmax", Said(of => of.Most)),
                ("Vavg", Said(of => of.Average)),
                ("Vmin", Said(of => of.Least)),
            ];
        }

        // ###########################################################################################
        // A duty cycle, under the graph (owner requests, 2026-12-04): "25.0%" - "-" for none.
        // ###########################################################################################
        public static string DutyText(double? duty) =>
            duty is double share ? (share * 100).ToString("0.0", CultureInfo.InvariantCulture) + "%" : "-";

        // The widest a value of it can be: a box as wide never changes its width with what it says - its time the furthest from the trigger
        // the screen reaches, the middle `timeOffset` seconds from it.
        public static IEnumerable<string> WidestCursorValues(double secondsPerDivision, int across, double timeOffset = 0) =>
            [
                new string(VirtualScopeWording.MomentText(-(Math.Abs(timeOffset) + secondsPerDivision * across / 2), secondsPerDivision).Select(each => char.IsDigit(each) ? '8' : each).ToArray()),
                "-88.8mV",
            ];

        // ---- the controls in the screen ---------------------------------------------------------

        // In the order they stand in (VirtualScopeView.Controls; owner request, 2026-12-04: "please show the controls in this order: T/DIV V/DIV
        // Trigger level Tigger type 0V position" - the trigger level first until then) - "0V", as the screen writes a volt.
        public static readonly string[] ControlNames = ["T/DIV", "V/DIV", "Trigger level", "Trigger type", "0V position"];

        // Where the trigger type stands among them: its cell picks one of TriggerTypes rather than turning a value up and down.
        public const int TriggerTypeControl = 3;

        // What they say of a screen set so - "-" for what is not known - its trigger type one of TriggerTypes.
        public static IReadOnlyList<string> ControlValues(
            double? triggerLevel, double? secondsPerDivision, double? voltsPerDivision, double? zeroVolts, string triggerType = "-") =>
            [
                VirtualScopeWording.TimeDiv(secondsPerDivision),
                BaselineSettingWords.VoltsDiv(voltsPerDivision) ?? "-",
                BaselineSettingWords.TriggerLevel(triggerLevel) ?? "-",
                triggerType,
                VirtualScopeWording.ZeroText(zeroVolts),
            ];

        // ###########################################################################################
        // "200µs/div | 2 GSa/s | Trigger CH1 rising 1.75V | triggered"
        // ###########################################################################################
        public static string SettingsLine(VirtualScopeSettings settings)
        {
            var parts = new List<string>
            {
                MicroSign.Shown(BaselineSettingWords.TimeDiv(settings.SecondsPerDivision) ?? ScopeFormatting.FormatTime(settings.SecondsPerDivision)) + "/div",
                VirtualScopeWording.SampleRateText(settings.SampleRate),
            };

            string? level = BaselineSettingWords.TriggerLevel(settings.TriggerLevel);
            parts.Add(level != null && settings.TriggerSource.Length > 0
                ? $"Trigger {VirtualScopeWording.ChannelName(settings.TriggerSource)} " +
                  (settings.Pulse is { } pulse ? VirtualScopeWording.PulseWords(pulse) : VirtualScopeWording.SlopeWord(settings.TriggerSlope)) + $" {level}"
                : $"Trigger {settings.TriggerMode.ToLowerInvariant()}");
            parts.Add(VirtualScopeWording.StatusWord(settings.TriggerStatus));

            return string.Join(" | ", parts);
        }

        // ###########################################################################################
        // What stands under the graph (owner request, 2026-12-03: "I want these data to show somewhere - maybe to the right of the
        // graph"), each "-" with nothing measured - a frequency too of a trace with none - and its duty cycle (owner request, 2026-12-04: "add the
        // "Duty" also to the bottom row, along the other values there"), "-" for a steady trace or one with no two rising edges - the frequency
        // LAST, after it (owner request, 2026-12-04: "please move this as the last in the row, after "Duty"").
        // ###########################################################################################
        public static IReadOnlyList<(string Name, string Value)> Readings(TraceMeasurements? measured)
        {
            string Said(Func<TraceMeasurements, double> of) => measured is null ? "-" : VirtualScopeWording.Volts(of(measured));

            return
            [
                ("Vpp", Said(of => of.PeakToPeak)),
                ("Vmax", Said(of => of.Maximum)),
                ("Vavg", Said(of => of.Average)),
                ("Vmin", Said(of => of.Minimum)),
                ("Duty", measured is { IsSteady: false, Duty: double duty } ? VirtualScopeWording.DutyText(duty) : "-"),
                ("Frequency", measured?.Frequency is double hertz && !measured.IsSteady ? TraceMeasurements.FrequencyText(hertz) : "-"),
            ];
        }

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

            (double scale, string unit) = magnitude >= 1 ? (1, "V") : magnitude >= 1e-3 ? (1e-3, "mV") : (1e-6, MicroSign.Sign + "V");
            double value = volts / scale;
            int decimals = Math.Max(0, 2 - (int)Math.Floor(Math.Log10(Math.Abs(value))));
            return Math.Round(value, decimals, MidpointRounding.AwayFromZero).ToString("0.###", CultureInfo.InvariantCulture) + unit;
        }

        // ###########################################################################################
        // "2 GSa/s", "500 MSa/s", "100 kSa/s"
        // ###########################################################################################
        public static string SampleRateText(double samplesPerSecond)
        {
            // A hair under counts: a nanosecond a point is 999999999.99 of them a second.
            (double scale, string unit) = samplesPerSecond >= 1e9 * AHair ? (1e9, "GSa/s")
                : samplesPerSecond >= 1e6 * AHair ? (1e6, "MSa/s")
                : samplesPerSecond >= 1e3 * AHair ? (1e3, "kSa/s")
                : (1, "Sa/s");
            return (samplesPerSecond / scale).ToString("0.###", CultureInfo.InvariantCulture) + " " + unit;
        }

        // Rigol's "CHAN1" is "CH1"; anything else - "EXT", "AC" - as it is.
        private static string ChannelName(string source) =>
            source.StartsWith("CHAN", StringComparison.OrdinalIgnoreCase) ? "CH" + source[4..] : source;


        // "500ns", "1.2µs"
        public static string PulseWidth(double seconds) => VirtualScopeWording.TimeDiv(seconds);

        // "high pulse longer than 1µs", "low pulse shorter than 500ns"
        public static string PulseWords(PulseTrigger pulse) =>
            $"{(pulse.High ? "high" : "low")} pulse {(pulse.Longer ? "longer" : "shorter")} than {VirtualScopeWording.PulseWidth(pulse.Seconds)}";

        // ###########################################################################################
        // THE KINDS OF TRIGGER, in the order the screen's "Trigger type" shows them (owner request, 2026-12-04: "the 3 trigger types should be
        // moved to there") - and what that cell says of a trigger: "-" for another kind, which CRT neither shows nor sets.
        // ###########################################################################################
        public static readonly string[] TriggerTypes = ["Rising", "Falling", "Pulse"];

        public static string TriggerTypeOf(string mode, string slope, PulseTrigger? pulse) =>
            pulse is not null ? TriggerTypes[2]
            : !mode.Equals("EDGE", StringComparison.OrdinalIgnoreCase) && mode.Length > 0 ? "-"
            : TriggerEdges.Of(slope) switch
            {
                TriggerEdges.Rising => TriggerTypes[0],
                TriggerEdges.Falling => TriggerTypes[1],
                _ => "-",
            };

        private static string SlopeWord(string slope) => TriggerEdges.Of(slope) switch
        {
            TriggerEdges.Rising => "rising",
            TriggerEdges.Falling => "falling",
            TriggerEdges.Either => "rising or falling",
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
