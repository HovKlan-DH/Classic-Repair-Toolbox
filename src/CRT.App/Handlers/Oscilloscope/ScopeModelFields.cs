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
    }

    // One value of an oscilloscope model the editor shows: its key (the main file's JSON name for
    // it), its words, what it is, and where it lives in the main file's row.
    public sealed record ScopeModelField(
        string Key,
        string Label,
        string Help,
        ScopeModelFieldKind Kind,
        ScopeCommand? Command,
        Func<MainDocument.OscilloscopeRow, string> Get,
        Action<MainDocument.OscilloscopeRow, string> Set);

    // ###########################################################################################
    // EVERY VALUE OF AN OSCILLOSCOPE MODEL THE OSCILLOSCOPE TAB'S EDITOR SHOWS, in the order shown
    // (CRT 4.0 step 5): the two settings, the sixteen commands - one per ScopeCommand, each with
    // "Try it" - and the two lists of steps the numpad keys move through. The words are the ones a
    // hobbyist with the scope's programming manual open needs; the Wiki's Main Excel page said the
    // same of each column. Every value of the main file's oscilloscope entry is here but the vendor
    // and series or model, which the editor's name boxes hold (ScopeModelFieldsTests counts them).
    //
    // And what a DEEP CAPTURE of the scope's own memory needs (the deep capture plan, 2026-12-01 -
    // DeepMemoryProfile): how CRT reads its trace, its memory depths, its screen, its fastest sample
    // rate, the most points a read gives, how fast it sends them and its command forcing a trigger.
    // None is a ScopeCommand: "Run full test suite" sends every command and stops at an empty one,
    // so a model without a deep capture would fail it - "Test deep capture" tries these.
    // ###########################################################################################
    public static class ScopeModelFields
    {
        public const string PortKey = "port";

        public const string WaitKey = "debounceTime";

        public const string TimeStepsKey = "timeDivList";

        public const string VoltsStepsKey = "voltsDivList";

        public const string FamilyKey = "waveformReading";

        public const string DepthsKey = "memoryDepths";

        public const string DivisionsKey = "screenDivisions";

        public const string SampleRateKey = "fastestSampleRate";

        public const string PointsPerReadKey = "pointsPerRead";

        public const string ReadSpeedKey = "readSpeed";

        public const string ForceTriggerKey = "forceTrigger";

        public const string PortProblem = "A network port is a number from 1 to 65535.";

        public const string WaitProblem = "Write a time with its unit, such as 100ms - or leave it empty for 250ms.";

        public const string NoSteps = "Empty, so the numpad keys cannot step - fill in every step your scope offers.";

        public static readonly IReadOnlyList<ScopeModelField> All =
        [
            ScopeModelFields.Field(PortKey, ScopeModelFieldKind.Setting, "Network port",
                "The port your scope takes SCPI commands on - 5025 for most scopes, 5555 for Rigol."),
            ScopeModelFields.Field(WaitKey, ScopeModelFieldKind.Setting, "Wait between commands",
                "How long CRT waits between commands, with its unit, such as 100ms. Empty is 250ms."),

            ScopeModelFields.CommandField("identify", ScopeCommand.Identify, "Identify",
                "Asks the scope who it is. It answers its vendor, model, serial number and firmware. Nearly always *IDN?"),
            ScopeModelFields.CommandField("drainErrorQueue", ScopeCommand.DrainErrorQueue, "Last error",
                "Asks for the next error the scope has kept, such as :SYSTem:ERRor? - an answer starting with 0 means no error."),
            ScopeModelFields.CommandField("operationComplete", ScopeCommand.OperationComplete, "Finished",
                "Asks whether the scope has finished the command before. Nearly always *OPC?"),
            ScopeModelFields.CommandField("clearStatistics", ScopeCommand.ClearStatistics, "Clear statistics",
                "Clears the scope's measurement statistics."),
            ScopeModelFields.CommandField("queryActiveTrigger", ScopeCommand.QueryActiveTrigger, "Trigger state",
                "Asks whether the scope is running, waiting or has triggered."),
            ScopeModelFields.CommandField("stop", ScopeCommand.Stop, "Stop",
                "Freezes what the screen shows, now."),
            ScopeModelFields.CommandField("single", ScopeCommand.Single, "Single",
                "Freezes the screen at the next trigger."),
            ScopeModelFields.CommandField("run", ScopeCommand.Run, "Run",
                "Starts capturing again."),
            ScopeModelFields.CommandField("queryTriggerMode", ScopeCommand.QueryTriggerMode, "Trigger mode",
                "Asks the trigger mode, such as Edge."),
            ScopeModelFields.CommandField("queryTriggerLevel", ScopeCommand.QueryTriggerLevel, "Read trigger level",
                "Asks the trigger level. The scope answers a number of volts."),
            ScopeModelFields.CommandField("setTriggerLevel", ScopeCommand.SetTriggerLevel, "Set trigger level",
                "Sets the trigger level. Write {0} where the volts go - without it CRT adds the value at the end."),
            ScopeModelFields.CommandField("queryTimeDiv", ScopeCommand.QueryTimeDiv, "Read time per division",
                "Asks the time base. The scope answers a number of seconds per division."),
            ScopeModelFields.CommandField("setTimeDiv", ScopeCommand.SetTimeDiv, "Set time per division",
                "Sets the time base. Write {0} where the seconds go - without it CRT adds the value at the end."),
            ScopeModelFields.CommandField("queryVoltsDiv", ScopeCommand.QueryVoltsDiv, "Read volts per division",
                "Asks the volts per division of channel 1. The scope answers a number of volts."),
            ScopeModelFields.CommandField("setVoltsDiv", ScopeCommand.SetVoltsDiv, "Set volts per division",
                "Sets the volts per division. Write {0} where the volts go - without it CRT adds the value at the end."),
            ScopeModelFields.CommandField("dumpImage", ScopeCommand.DumpImage, "Screen picture",
                "Fetches what the screen shows, as a picture. This differs the most between vendors."),

            ScopeModelFields.Field(TimeStepsKey, ScopeModelFieldKind.StepList, "Time per division steps",
                "Every time per division your scope offers, separated by commas, such as 1us,2us,5us. The numpad keys step through them."),
            ScopeModelFields.Field(VoltsStepsKey, ScopeModelFieldKind.StepList, "Volts per division steps",
                "Every volts per division your scope offers, separated by commas, such as 500mV,1V,2V. The numpad keys step through them."),

            ScopeModelFields.Field(FamilyKey, ScopeModelFieldKind.DeepCapture, "Reads its points as",
                $"How CRT reads your scope's points and memory - one of {string.Join(", ", WaveformFamilies.All)}, the commands of Rigol's " +
                "DS2000A series, tried on a DS2202A. Empty: no deep capture."),
            ScopeModelFields.Field(DepthsKey, ScopeModelFieldKind.DeepCapture, "Memory depths",
                "Every memory depth your scope offers with one channel on, in points, separated by commas, such as 14k,140k,1.4M,14M - " +
                "its acquire menu lists them."),
            ScopeModelFields.Field(DivisionsKey, ScopeModelFieldKind.DeepCapture, "Divisions across the screen",
                "How many divisions your scope's screen has across - count the grid's squares from left to right, such as 10, 12 or 14."),
            ScopeModelFields.Field(SampleRateKey, ScopeModelFieldKind.DeepCapture, "Fastest sample rate",
                "Its fastest sample rate with one channel on, such as 2GSa/s - its data sheet says, and often the front of the scope."),
            ScopeModelFields.Field(PointsPerReadKey, ScopeModelFieldKind.DeepCapture, "Points a read",
                "The most points one read of its memory gives - its programming manual says, often 250k."),
            ScopeModelFields.Field(ReadSpeedKey, ScopeModelFieldKind.DeepCapture, "Read speed",
                "How fast it sends points, such as 200KB/s - \"Test deep capture\" measures it."),
            ScopeModelFields.Field(ForceTriggerKey, ScopeModelFieldKind.DeepCapture, "Force trigger",
                "Triggers at once, for a pin whose level never crosses the trigger level, such as :TFORce - its programming manual " +
                "names it."),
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

                case DivisionsKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParseDivisions(text, out _) ? null : ScopeModelNumbers.DivisionsProblem;

                case SampleRateKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParseSampleRate(text, out _) ? null : ScopeModelNumbers.SampleRateProblem;

                case PointsPerReadKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParsePoints(text, out _) ? null : ScopeModelNumbers.PointsProblem;

                case ReadSpeedKey:
                    return text.Length == 0 || ScopeModelNumbers.TryParseBytesPerSecond(text, out _) ? null : ScopeModelNumbers.ReadSpeedProblem;

                default:
                    return null;
            }
        }

        // Whether a value wrong for `field` is kept back rather than saved (see ProblemOf).
        public static bool IsHeldBackWhenWrong(ScopeModelField field) => field.Kind == ScopeModelFieldKind.Setting;

        // ###########################################################################################
        // A model's deep capture as its values say it (DeepMemoryProfile) - null, with what is missing or
        // wrong, when it has none CRT can use.
        // ###########################################################################################
        public static DeepMemoryProfile? DeepMemoryOf(OscilloscopeEntry model, out IReadOnlyList<string> problems) =>
            DeepMemoryProfile.Read(
                model.WaveformReading, model.MemoryDepths, model.ScreenDivisions, model.FastestSampleRate, model.PointsPerRead,
                model.ReadSpeed, out problems);

        private static ScopeModelField CommandField(string key, ScopeCommand command, string label, string help) =>
            ScopeModelFields.Field(key, ScopeModelFieldKind.Command, label, help, command);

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
}
