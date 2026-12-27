using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    public enum ScopeModelFieldKind
    {
        Setting,
        Command,
        StepList,
        DeepCapture,
        DeepCaptureTrigger,
        DeepCaptureCommand,
    }

    // One value of an oscilloscope model the editor shows: its key (the main file's JSON name for
    // it), its words, what it is in one line, and where it lives in the main file's row. The rest - what
    // CRT does with it, where it is found, what it looks like on a Rigol - is its section of the Wiki's
    // "Oscilloscope-model" page, which its "Learn more" opens (WikiAnchor).
    public sealed record ScopeModelField(
        string Key,
        string Label,
        string Help,
        ScopeModelFieldKind Kind,
        ScopeCommand? Command,
        Func<MainDocument.OscilloscopeRow, string> Get,
        Action<MainDocument.OscilloscopeRow, string> Set)
    {
        // One as it is typed, shown greyed in its empty box - said of a deep capture's values, which nobody knows by heart.
        public string Example { get; init; } = string.Empty;

        // Its section of the Wiki page, by its heading: GitHub's anchor of the label (WikiAnchors).
        public string WikiAnchor => WikiAnchors.Of(this.Label);
    }

    // ###########################################################################################
    // EVERY VALUE OF AN OSCILLOSCOPE MODEL THE OSCILLOSCOPE TAB'S EDITOR SHOWS, in the order shown
    // (CRT 4.0 step 5), in two parts (GroupOf): the scope's - the two settings, the commands the numpad
    // keys, synchronizing and a screen capture send, each with "Try it", and the two lists of steps the
    // keys move through - then a DEEP CAPTURE's: what it needs of the scope's own memory (the deep
    // capture plan, 2026-12-01 - DeepMemoryProfile), forcing a trigger and what it triggers on
    // (ScopeTriggerTypes), and every other command it sends (owner request, 2026-12-04: "do not use any
    // builtin commands" - DeepCaptureCommands). Every value of
    // the main file's oscilloscope entry is here but the vendor and series or model, which the
    // editor's name boxes hold (ScopeModelFieldsTests counts them).
    //
    // EACH SAYS WHAT IT IS IN ONE LINE, AND "LEARN MORE" OPENS ITS SECTION OF THE WIKI (owner request,
    // 2026-12-04: "I would like a "Learn more" per field on this tab, navigating to Wiki and then have
    // some elaborative information there, instead of having so much text in the UI"): the page
    // AppConfig.WikiPageOscilloscopeModel, a heading per value worded as its label - so a label
    // changed is a heading changed (WikiHelpPageNamesTests).
    // ###########################################################################################
    public static class ScopeModelFields
    {
        public const string PortKey = "port";

        public const string WaitKey = "debounceTime";

        public const string TimeStepsKey = "timeDivList";

        public const string VoltsStepsKey = "voltsDivList";

        public const string FamilyKey = "waveformReading";

        public const string DepthsKey = "memoryDepths";

        public const string DivisionsDownKey = "screenDivisionsDown";

        public const string SampleRateKey = "fastestSampleRate";

        public const string PointsPerReadKey = "pointsPerRead";

        public const string ForceTriggerKey = "forceTrigger";

        public const string PortProblem = "A network port is a number from 1 to 65535.";

        public const string WaitProblem = "Write a time with its unit, such as 100ms - or leave it empty for 250ms.";

        public const string NoSteps = "Empty, so the numpad keys cannot step - fill in every step your scope offers.";

        // What a put-back command says - each sets a setting back as a deep capture found it.
        private const string SetBack = "{0} where the scope's own answer goes.";

        public static readonly IReadOnlyList<ScopeModelField> All =
        [
            ScopeModelFields.Field(PortKey, ScopeModelFieldKind.Setting, "Network port",
                "The port your scope takes SCPI commands on."),
            ScopeModelFields.Field(WaitKey, ScopeModelFieldKind.Setting, "Wait between commands",
                "How long CRT waits between two commands, such as 100ms. Empty is 250ms."),

            ScopeModelFields.CommandField("identify", ScopeCommand.Identify, "Identify",
                "Asks the scope who it is."),
            ScopeModelFields.CommandField("drainErrorQueue", ScopeCommand.DrainErrorQueue, "Last error",
                "Asks for the oldest error the scope has kept."),
            ScopeModelFields.CommandField("operationComplete", ScopeCommand.OperationComplete, "Finished",
                "Asks whether the scope has finished the commands sent before."),
            ScopeModelFields.CommandField("clearStatistics", ScopeCommand.ClearStatistics, "Clear statistics",
                "Clears the scope's measurement statistics."),
            ScopeModelFields.CommandField("queryActiveTrigger", ScopeCommand.QueryActiveTrigger, "Trigger state",
                "Asks whether the scope runs, waits for a trigger, has triggered or has stopped."),
            ScopeModelFields.CommandField("stop", ScopeCommand.Stop, "Stop",
                "Stops the scope - the screen stays as it is."),
            ScopeModelFields.CommandField("single", ScopeCommand.Single, "Single",
                "Captures once, at the next trigger, then stops."),
            ScopeModelFields.CommandField("run", ScopeCommand.Run, "Run",
                "Starts the scope capturing again."),
            ScopeModelFields.CommandField("queryTriggerMode", ScopeCommand.QueryTriggerMode, "Trigger mode",
                "Asks what kind of trigger the scope uses, such as an edge or a pulse."),
            ScopeModelFields.CommandField("queryTriggerLevel", ScopeCommand.QueryTriggerLevel, "Read trigger level",
                "Asks the edge trigger's level, in volts."),
            ScopeModelFields.CommandField("setTriggerLevel", ScopeCommand.SetTriggerLevel, "Set trigger level",
                "Sets the edge trigger's level - {0} where the volts go."),

            ScopeModelFields.CommandField("queryTimeDiv", ScopeCommand.QueryTimeDiv, "Read time per division",
                "Asks the time per division, in seconds."),
            ScopeModelFields.CommandField("setTimeDiv", ScopeCommand.SetTimeDiv, "Set time per division",
                "Sets the time per division - {0} where the seconds go."),
            ScopeModelFields.CommandField("queryVoltsDiv", ScopeCommand.QueryVoltsDiv, "Read volts per division",
                "Asks channel 1's volts per division."),
            ScopeModelFields.CommandField("setVoltsDiv", ScopeCommand.SetVoltsDiv, "Set volts per division",
                "Sets channel 1's volts per division - {0} where the volts go."),
            ScopeModelFields.CommandField("dumpImage", ScopeCommand.DumpImage, "Screen picture",
                "Fetches what the screen shows, as a picture."),

            ScopeModelFields.Field(TimeStepsKey, ScopeModelFieldKind.StepList, "Time per division steps",
                "Every time per division your scope offers, separated by commas."),
            ScopeModelFields.Field(VoltsStepsKey, ScopeModelFieldKind.StepList, "Volts per division steps",
                "Every volts per division your scope offers, separated by commas."),

            ScopeModelFields.DeepField(FamilyKey, "How CRT reads its points",
                "Whose way of answering CRT reads the scope by. Choosing one fills its commands into the empty boxes.",
                string.Empty),
            ScopeModelFields.DeepField(DepthsKey, "Memory depths",
                "Every memory depth it offers with one channel on, separated by commas.",
                "14k,140k,1.4M,14M"),
            ScopeModelFields.DeepField(DivisionsDownKey, "Y-axis divisions",
                "How many divisions its screen has from top to bottom. Empty is 8.",
                "8 or 10"),
            ScopeModelFields.DeepField(SampleRateKey, "Fastest sample rate",
                "How many points a second it takes at its fastest, with one channel on.",
                "2GSa/s or 500MSa/s"),
            ScopeModelFields.DeepField(PointsPerReadKey, "Points a read",
                "The most points it sends in one answer.",
                "250k"),

            // What a deep capture triggers on and on which channel, and forcing a trigger - only a deep capture sends them, so they stand
            // in its part of the editor (owner decision, 2026-12-05, asked: "Into Deep capture" - "Force trigger" stood among the commands
            // since 2026-12-03 and the trigger types after "Set trigger level" since 2026-12-04, both owner placements, before the
            // editor had a part of its own for a deep capture).
            ScopeModelFields.TriggerField(ForceTriggerKey, ScopeCommand.ForceTrigger, "Force trigger",
                "Triggers at once, whatever the pin does. Empty: CRT does without."),
            ScopeModelFields.TriggerField("queryTriggerEdge", ScopeCommand.QueryTriggerEdge, "Read trigger edge",
                "Asks which edge the trigger is on."),
            ScopeModelFields.TriggerField("triggerRisingEdge", ScopeCommand.TriggerRisingEdge, "Trigger on a rising edge",
                "Sets the trigger to a rising edge."),
            ScopeModelFields.TriggerField("triggerFallingEdge", ScopeCommand.TriggerFallingEdge, "Trigger on a falling edge",
                "Sets the trigger to a falling edge."),
            ScopeModelFields.TriggerField("queryPulseTrigger", ScopeCommand.QueryPulseTrigger, "Read pulse trigger",
                "Asks which pulse the trigger looks for."),
            ScopeModelFields.TriggerField("queryPulseWidthLonger", ScopeCommand.QueryPulseWidthLonger, "Read pulse width (longer than)",
                "Asks the width a pulse must be longer than, in seconds."),
            ScopeModelFields.TriggerField("queryPulseWidthShorter", ScopeCommand.QueryPulseWidthShorter, "Read pulse width (shorter than)",
                "Asks the width a pulse must be shorter than, in seconds."),
            ScopeModelFields.TriggerField("triggerHighPulseLonger", ScopeCommand.TriggerHighPulseLonger, "Trigger on a high pulse longer than",
                "Sets the trigger to a high pulse longer than a width - {0} where the seconds go."),
            ScopeModelFields.TriggerField("triggerHighPulseShorter", ScopeCommand.TriggerHighPulseShorter, "Trigger on a high pulse shorter than",
                "Sets the trigger to a high pulse shorter than a width - {0} where the seconds go."),
            ScopeModelFields.TriggerField("triggerLowPulseLonger", ScopeCommand.TriggerLowPulseLonger, "Trigger on a low pulse longer than",
                "Sets the trigger to a low pulse longer than a width - {0} where the seconds go."),
            ScopeModelFields.TriggerField("triggerLowPulseShorter", ScopeCommand.TriggerLowPulseShorter, "Trigger on a low pulse shorter than",
                "Sets the trigger to a low pulse shorter than a width - {0} where the seconds go."),
            ScopeModelFields.TriggerField("queryPulseTriggerLevel", ScopeCommand.QueryPulseTriggerLevel, "Read pulse trigger level",
                "Asks the pulse trigger's level, in volts."),
            ScopeModelFields.TriggerField("setPulseTriggerLevel", ScopeCommand.SetPulseTriggerLevel, "Set pulse trigger level",
                "Sets the pulse trigger's level - {0} where the volts go."),
            ScopeModelFields.TriggerField("queryEdgeTriggerSource", ScopeCommand.QueryEdgeTriggerSource, "Read edge trigger channel",
                "Asks which channel the edge trigger looks at."),
            ScopeModelFields.TriggerField("edgeTriggerOnChannel1", ScopeCommand.EdgeTriggerOnChannel1, "Edge trigger on channel 1",
                "Sets the edge trigger to look at channel 1."),
            ScopeModelFields.TriggerField("queryPulseTriggerSource", ScopeCommand.QueryPulseTriggerSource, "Read pulse trigger channel",
                "Asks which channel the pulse trigger looks at."),
            ScopeModelFields.TriggerField("pulseTriggerOnChannel1", ScopeCommand.PulseTriggerOnChannel1, "Pulse trigger on channel 1",
                "Sets the pulse trigger to look at channel 1."),

            ScopeModelFields.DeepCommandField("queryMemoryDepth", ScopeCommand.QueryMemoryDepth, "Read memory depth",
                "Asks how many points its memory holds now."),
            ScopeModelFields.DeepCommandField("setMemoryDepth", ScopeCommand.SetMemoryDepth, "Set memory depth",
                "Sets how many points its memory holds - {0} where the points go."),
            ScopeModelFields.DeepCommandField("querySampleRate", ScopeCommand.QuerySampleRate, "Read sample rate",
                "Asks how many points a second it takes now."),
            ScopeModelFields.DeepCommandField("queryTriggerSweep", ScopeCommand.QueryTriggerSweep, "Read trigger sweep",
                "Asks the trigger's sweep - automatic, normal or single."),
            ScopeModelFields.DeepCommandField("setTriggerSweep", ScopeCommand.SetTriggerSweep, "Set trigger sweep",
                "Sets the trigger's sweep back as it was found - " + SetBack),
            ScopeModelFields.DeepCommandField("queryTimeOffset", ScopeCommand.QueryTimeOffset, "Read time offset",
                "Asks how far the screen's middle is from the trigger, in seconds."),
            ScopeModelFields.DeepCommandField("queryChannelShown", ScopeCommand.QueryChannelShown, "Read whether channel 1 is on",
                "Asks whether channel 1 is switched on."),
            ScopeModelFields.DeepCommandField("queryChannelOffset", ScopeCommand.QueryChannelOffset, "Read channel 1 offset",
                "Asks how far channel 1's 0 V is moved, in volts."),
            ScopeModelFields.DeepCommandField("setChannelOffset", ScopeCommand.SetChannelOffset, "Set channel 1 offset",
                "Moves channel 1's 0 V - {0} where the volts go."),
            ScopeModelFields.DeepCommandField("queryChannelCoupling", ScopeCommand.QueryChannelCoupling, "Read channel 1 coupling",
                "Asks channel 1's coupling, such as DC."),
            ScopeModelFields.DeepCommandField("queryWaveformSource", ScopeCommand.QueryWaveformSource, "Read waveform channel",
                "Asks which channel the waveform reader sends."),
            ScopeModelFields.DeepCommandField("setWaveformSource", ScopeCommand.SetWaveformSource, "Set waveform channel",
                "Sets the waveform reader's channel back as it was found - " + SetBack),
            ScopeModelFields.DeepCommandField("waveformFromChannel1", ScopeCommand.WaveformFromChannel1, "Waveform from channel 1",
                "Sets the waveform reader to channel 1."),
            ScopeModelFields.DeepCommandField("queryWaveformMode", ScopeCommand.QueryWaveformMode, "Read waveform mode",
                "Asks whether the waveform reader sends the screen's points or the memory's."),
            ScopeModelFields.DeepCommandField("setWaveformMode", ScopeCommand.SetWaveformMode, "Set waveform mode",
                "Sets the waveform reader's mode back as it was found - " + SetBack),
            ScopeModelFields.DeepCommandField("waveformFromScreen", ScopeCommand.WaveformFromScreen, "Waveform from the screen",
                "Sets the waveform reader to the screen's points."),
            ScopeModelFields.DeepCommandField("waveformFromMemory", ScopeCommand.WaveformFromMemory, "Waveform from the memory",
                "Sets the waveform reader to the memory's points."),
            ScopeModelFields.DeepCommandField("queryWaveformFormat", ScopeCommand.QueryWaveformFormat, "Read waveform format",
                "Asks how the waveform reader sends each point."),
            ScopeModelFields.DeepCommandField("setWaveformFormat", ScopeCommand.SetWaveformFormat, "Set waveform format",
                "Sets the waveform reader's format back as it was found - " + SetBack),
            ScopeModelFields.DeepCommandField("waveformAsBytes", ScopeCommand.WaveformAsBytes, "Waveform as bytes",
                "Sets the waveform reader to send a byte a point - or two, as Siglent's series do and those over 8 bits must."),
            ScopeModelFields.DeepCommandField("queryWaveformStart", ScopeCommand.QueryWaveformStart, "Read waveform start",
                "Asks the first point the waveform reader sends."),
            ScopeModelFields.DeepCommandField("setWaveformStart", ScopeCommand.SetWaveformStart, "Set waveform start",
                "Sets the first point the waveform reader sends - {0} where the point goes."),
            ScopeModelFields.DeepCommandField("queryWaveformStop", ScopeCommand.QueryWaveformStop, "Read waveform stop",
                "Asks the last point the waveform reader sends."),
            ScopeModelFields.DeepCommandField("setWaveformStop", ScopeCommand.SetWaveformStop, "Set waveform stop",
                "Sets the last point the waveform reader sends - {0} where the point goes."),
            ScopeModelFields.DeepCommandField("queryWaveformPreamble", ScopeCommand.QueryWaveformPreamble, "Read waveform scale",
                "Asks the time and volts of the waveform reader's points."),
            ScopeModelFields.DeepCommandField("queryWaveformData", ScopeCommand.QueryWaveformData, "Read waveform points",
                "Asks for the waveform reader's points."),
            ScopeModelFields.DeepCommandField("queryCounterSource", ScopeCommand.QueryCounterSource, "Read counter channel",
                "Asks which channel the frequency counter counts. Empty: CRT does without."),
            ScopeModelFields.DeepCommandField("queryCounterValue", ScopeCommand.QueryCounterValue, "Read counter frequency",
                "Asks the frequency the counter counts. Empty: CRT does without."),
        ];

        private static readonly IReadOnlyDictionary<ScopeCommand, ScopeModelField> ByCommand =
            ScopeModelFields.All.Where(field => field.Command is not null).ToDictionary(field => field.Command!.Value);

        // The command field of `command`.
        public static ScopeModelField Of(ScopeCommand command) =>
            ScopeModelFields.ByCommand.TryGetValue(command, out ScopeModelField? field)
                ? field
                : throw new ArgumentOutOfRangeException(nameof(command), command, "Unknown scope command");

        // ###########################################################################################
        // What is wrong with `value` for `field` - null when nothing. A setting that is wrong is not
        // saved (the tab reads it as a number or a time); a step list is saved anyway and its
        // problem said: the steps CRT can read still work, and the user may be half way through.
        // A command is the scope's business - Try it says whether it works.
        // ###########################################################################################
        public static string? ProblemOf(ScopeModelField field, string? value)
        {
            ArgumentNullException.ThrowIfNull(field);

            string text = value?.Trim() ?? string.Empty;

            switch (field.Key)
            {
                case PortKey:
                    return int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int port) && port is >= 1 and <= 65535
                        ? null
                        : ScopeModelFields.PortProblem;

                case WaitKey:
                    return text.Length == 0 || ScopeValueMapper.TryParseTimeValue(text, out _) ? null : ScopeModelFields.WaitProblem;

                case TimeStepsKey:
                case VoltsStepsKey:
                    if (text.Length == 0)
                    {
                        return ScopeModelFields.NoSteps;
                    }

                    bool isTime = field.Key == TimeStepsKey;

                    string[] unreadable = text
                        .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                        .Where(step => isTime ? !ScopeValueMapper.TryParseTimeValue(step, out _) : !ScopeValueMapper.TryParseVoltageValue(step, out _))
                        .ToArray();

                    return unreadable.Length == 0
                        ? null
                        : $"CRT cannot read {string.Join(", ", unreadable.Select(step => $"\"{step}\""))} - write each step with its unit, such as {(isTime ? "5us" : "500mV")}.";

                // A deep capture's values may be empty - "Test deep capture" says what it needs; typed, they must read.
                case FamilyKey:
                    return text.Length == 0 || WaveformFamilies.Find(text) != null
                        ? null
                        : $"CRT has no way of reading \"{text}\" - write one of {string.Join(", ", WaveformFamilies.All)}.";

                case DepthsKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParsePointsList(text, out _) ? null : ScopeModelNumbers.PointsListProblem(text);

                case DivisionsDownKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParseDivisions(text, out _) ? null : ScopeModelNumbers.DivisionsDownProblem;

                case SampleRateKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParseSampleRate(text, out _) ? null : ScopeModelNumbers.SampleRateProblem;

                case PointsPerReadKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParsePoints(text, out _) ? null : ScopeModelNumbers.PointsProblem;

                default:
                    return null;
            }
        }

        // The editor's heading over a kind of value - its section of the Wiki page too.
        public static string HeadingOf(ScopeModelFieldKind kind) => kind switch
        {
            ScopeModelFieldKind.Setting => "Settings",
            ScopeModelFieldKind.Command => "Commands",
            ScopeModelFieldKind.DeepCapture => "Values",
            ScopeModelFieldKind.DeepCaptureTrigger => "Trigger commands",
            ScopeModelFieldKind.DeepCaptureCommand => "Capture commands",
            _ => "Steps",
        };

        // ###########################################################################################
        // THE EDITOR'S TWO PARTS, each in a frame of its own (owner request, 2026-12-05: "the "normal" scope commands are at top, because
        // this may be what most people want to focus on, and then only a few hardcore wants to tackle the commands for the deep scan"):
        // what the numpad keys, synchronizing a baseline and a screen capture use, then everything only a deep capture needs. The part's
        // title is a section of the Wiki page too.
        // ###########################################################################################
        public const string ScopeGroup = "Oscilloscope";

        public const string DeepCaptureGroup = "Deep capture";

        public static string GroupOf(ScopeModelFieldKind kind) =>
            kind is ScopeModelFieldKind.DeepCapture or ScopeModelFieldKind.DeepCaptureTrigger or ScopeModelFieldKind.DeepCaptureCommand
                ? ScopeModelFields.DeepCaptureGroup
                : ScopeModelFields.ScopeGroup;

        // Whether a value wrong for `field` is kept back rather than saved (see ProblemOf).
        public static bool IsHeldBackWhenWrong(ScopeModelField field) => field.Kind == ScopeModelFieldKind.Setting;

        // ###########################################################################################
        // A model's deep capture as its values and what "Test deep capture" measured say it (DeepMemoryProfile) - null, with what is
        // missing or wrong, when it has none CRT can use: its values, and every command a deep capture cannot do without
        // (DeepCaptureCommands.Required). The test reads it with what it has measured so far.
        // ###########################################################################################
        public static DeepMemoryProfile? DeepMemoryOf(OscilloscopeEntry model, DeepCaptureMeasured measured, out IReadOnlyList<DeepValueProblem> problems)
        {
            ArgumentNullException.ThrowIfNull(model);

            DeepMemoryProfile? profile = DeepMemoryProfile.Read(
                model.WaveformReading, model.MemoryDepths, model.FastestSampleRate, model.PointsPerRead, model.ScreenDivisionsDown,
                measured, out IReadOnlyList<DeepValueProblem> valueProblems);

            ScopeCommands commands = ScopeCommands.Of(model);
            if (DeepCaptureCommands.Problem(commands) is not { } missing)
            {
                problems = valueProblems;
                return profile;
            }

            problems =
            [
                .. valueProblems,
                new DeepValueProblem(DeepCaptureCommands.MissingIn(commands).Select(command => ScopeModelFields.Of(command).Key).ToList(), missing),
            ];
            return null;
        }

        private static ScopeModelField DeepField(string key, string label, string help, string example) =>
            ScopeModelFields.Field(key, ScopeModelFieldKind.DeepCapture, label, help) with { Example = example };

        private static ScopeModelField CommandField(string key, ScopeCommand command, string label, string help) =>
            ScopeModelFields.Field(key, ScopeModelFieldKind.Command, label, help, command);

        private static ScopeModelField TriggerField(string key, ScopeCommand command, string label, string help) =>
            ScopeModelFields.Field(key, ScopeModelFieldKind.DeepCaptureTrigger, label, help, command);

        private static ScopeModelField DeepCommandField(string key, ScopeCommand command, string label, string help) =>
            ScopeModelFields.Field(key, ScopeModelFieldKind.DeepCaptureCommand, label, help, command);

        // ###########################################################################################
        // A field read and written by its KEY - the main file's name for the value - through the one
        // map of a model's values (OscilloscopeModelValues; code review, 2026-10-29: a switch of its
        // own here was the third copy). The words are this table's; where the value lives is not.
        // ###########################################################################################
        private static ScopeModelField Field(string key, ScopeModelFieldKind kind, string label, string help, ScopeCommand? command = null) => new(
            key,
            label,
            help,
            kind,
            command,
            row => OscilloscopeModelValues.Get(row, key),
            (row, value) => OscilloscopeModelValues.Set(row, key, value));
    }

    // ###########################################################################################
    // A HEADING'S ANCHOR ON A GITHUB WIKI PAGE, as GitHub makes it: lower case, every character but a letter, a digit, a space, "-" and
    // "_" left out, each space a "-" ("Read pulse width (longer than)" is "read-pulse-width-longer-than"). What a "Learn more" adds to the
    // page's address after "#".
    // ###########################################################################################
    public static class WikiAnchors
    {
        public static string Of(string heading) =>
            new((heading ?? string.Empty).Trim().ToLowerInvariant()
                .Where(letter => char.IsLetterOrDigit(letter) || letter is ' ' or '-' or '_')
                .Select(letter => letter == ' ' ? '-' : letter)
                .ToArray());
    }
}
