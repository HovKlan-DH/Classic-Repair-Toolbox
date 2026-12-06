using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A SETTING SENT, AND READ BACK (ScopePutBack): `Command` sent - several commands separated by ";" each on its own - and where
    // `Query` is given, it is asked after and must answer `Value` ("1.400000e+06" is 1400000 - ScopeSnapshot.SameAnswer).
    // ###########################################################################################
    public sealed record ScopeSetting(string Command, string? Query = null, string? Value = null);

    // ###########################################################################################
    // THE COMMANDS A MODEL SENDS ITS SCOPE, AS ITS VALUES SAY THEM - AND NOTHING ELSE (owner request, 2026-12-04: "do not use any
    // builtin commands. Everything must be available for the user, so we can get their scopes supported for this deep capture"). The
    // live screen, a deep capture, "Test deep capture", "Try it" and everything they put back take their commands from here; an empty
    // value is a command the model does not have, and what needs it says so (DeepCaptureCommands.Problem) or does without it.
    // ###########################################################################################
    public sealed class ScopeCommands
    {
        private readonly OscilloscopeEntry thisModel;

        private ScopeCommands(OscilloscopeEntry model) => this.thisModel = model;

        public static ScopeCommands Of(OscilloscopeEntry model)
        {
            ArgumentNullException.ThrowIfNull(model);

            return new ScopeCommands(model);
        }

        public static ScopeCommands Of(MainDocument.OscilloscopeRow model) => ScopeCommands.Of(OscilloscopeEntry.From(model));

        // The model's command - empty for one it does not have.
        public string this[ScopeCommand command] => ScopeCommandResolver.GetCommandText(this.thisModel, command).Trim();

        public bool Has(ScopeCommand command) => this[command].Length > 0;

        // `set` with `value` where "{0}" stands (after a space where nothing does), read back by `read` - a setting put back as found.
        public ScopeSetting Setting(ScopeCommand set, ScopeCommand read, string value) =>
            new(ScopeFormatting.FillText(this[set], value), this[read], value);

        // `command` as it is, nothing read back - empty when the model has none, which is sent as nothing.
        public ScopeSetting Plain(ScopeCommand command) => new(this[command]);

        // ###########################################################################################
        // The command of the model `sent` was - the text of one, or of a part of one of several (ScopeFormatting.SplitCommands),
        // with a value where "{0}" stands or after a space - null for none; one sent as it stands before one it fits as a pattern
        // (":WAVeform:SOURce CHANnel1" is "Waveform from channel 1" before it is "Set waveform channel"). What "Test deep capture"
        // names when a step goes wrong at it.
        // ###########################################################################################
        public ScopeCommand? CommandOf(string sent)
        {
            ArgumentNullException.ThrowIfNull(sent);

            string text = sent.Trim();
            List<(ScopeCommand Command, string Part)> parts = Enum.GetValues<ScopeCommand>()
                .SelectMany(command => ScopeFormatting.SplitCommands(this[command]).Select(part => (command, part.Trim())))
                .Where(pair => pair.Item2.Length > 0)
                .ToList();

            foreach ((ScopeCommand command, string part) in parts)
            {
                if (string.Equals(part, text, StringComparison.OrdinalIgnoreCase))
                {
                    return command;
                }
            }

            foreach ((ScopeCommand command, string part) in parts)
            {
                int hole = part.IndexOf("{0}", StringComparison.Ordinal);
                bool fits = hole >= 0
                    ? text.Length >= part.Length - 3
                      && text.StartsWith(part[..hole], StringComparison.OrdinalIgnoreCase)
                      && text.EndsWith(part[(hole + 3)..], StringComparison.OrdinalIgnoreCase)
                    : text.StartsWith(part + " ", StringComparison.OrdinalIgnoreCase);
                if (fits)
                {
                    return command;
                }
            }

            return null;
        }
    }

    // ###########################################################################################
    // THE COMMANDS ONLY A DEEP CAPTURE SENDS (owner request, 2026-12-04), each a value of the model with "Try it": which channel the
    // trigger looks at, the memory, the sample rate and the trigger's sweep, the time offset and channel 1's display, offset and coupling,
    // the waveform reader - its channel, mode, format and read range, each read, set to what a capture reads and set back as found - its
    // scale and its points, and the frequency counter. With what it cannot do without: a deep capture is offered only once each of
    // Required has a command (ScopeModelFields.DeepMemoryOf). The answers are read as Rigol's DS and MSO series give them
    // (WaveformFamilies) - another maker's need a reading of their own in CRT, whatever the commands.
    // ###########################################################################################
    public static class DeepCaptureCommands
    {
        public static readonly IReadOnlyList<ScopeCommand> All =
        [
            ScopeCommand.QueryEdgeTriggerSource,
            ScopeCommand.EdgeTriggerOnChannel1,
            ScopeCommand.QueryPulseTriggerSource,
            ScopeCommand.PulseTriggerOnChannel1,
            ScopeCommand.QueryMemoryDepth,
            ScopeCommand.SetMemoryDepth,
            ScopeCommand.QuerySampleRate,
            ScopeCommand.QueryTriggerSweep,
            ScopeCommand.SetTriggerSweep,
            ScopeCommand.QueryTimeOffset,
            ScopeCommand.QueryChannelShown,
            ScopeCommand.QueryChannelOffset,
            ScopeCommand.SetChannelOffset,
            ScopeCommand.QueryChannelCoupling,
            ScopeCommand.QueryWaveformSource,
            ScopeCommand.SetWaveformSource,
            ScopeCommand.WaveformFromChannel1,
            ScopeCommand.QueryWaveformMode,
            ScopeCommand.SetWaveformMode,
            ScopeCommand.WaveformFromScreen,
            ScopeCommand.WaveformFromMemory,
            ScopeCommand.QueryWaveformFormat,
            ScopeCommand.SetWaveformFormat,
            ScopeCommand.WaveformAsBytes,
            ScopeCommand.QueryWaveformStart,
            ScopeCommand.SetWaveformStart,
            ScopeCommand.QueryWaveformStop,
            ScopeCommand.SetWaveformStop,
            ScopeCommand.QueryWaveformPreamble,
            ScopeCommand.QueryWaveformData,
            ScopeCommand.QueryCounterSource,
            ScopeCommand.QueryCounterValue,
        ];

        // ###########################################################################################
        // What a deep capture and its live screen cannot do without - the older commands they send too among them. Done without, each
        // quietly: forcing a trigger (a steady pin's capture waits for one), the pulse's readings and channel, setting what it triggers on and
        // its channel, the trigger level, channel 1's offset set and its coupling, and the frequency counter.
        // ###########################################################################################
        public static readonly IReadOnlyList<ScopeCommand> Required =
        [
            ScopeCommand.OperationComplete,
            ScopeCommand.QueryActiveTrigger,
            ScopeCommand.Stop,
            ScopeCommand.Single,
            ScopeCommand.Run,
            ScopeCommand.QueryTriggerMode,
            ScopeCommand.QueryTriggerLevel,
            ScopeCommand.QueryTriggerEdge,
            ScopeCommand.QueryEdgeTriggerSource,
            ScopeCommand.QueryTimeDiv,
            ScopeCommand.QueryVoltsDiv,
            ScopeCommand.QueryMemoryDepth,
            ScopeCommand.SetMemoryDepth,
            ScopeCommand.QuerySampleRate,
            ScopeCommand.QueryTriggerSweep,
            ScopeCommand.SetTriggerSweep,
            ScopeCommand.QueryTimeOffset,
            ScopeCommand.QueryChannelShown,
            ScopeCommand.QueryChannelOffset,
            ScopeCommand.QueryWaveformSource,
            ScopeCommand.SetWaveformSource,
            ScopeCommand.WaveformFromChannel1,
            ScopeCommand.QueryWaveformMode,
            ScopeCommand.SetWaveformMode,
            ScopeCommand.WaveformFromScreen,
            ScopeCommand.WaveformFromMemory,
            ScopeCommand.QueryWaveformFormat,
            ScopeCommand.SetWaveformFormat,
            ScopeCommand.WaveformAsBytes,
            ScopeCommand.QueryWaveformStart,
            ScopeCommand.SetWaveformStart,
            ScopeCommand.QueryWaveformStop,
            ScopeCommand.SetWaveformStop,
            ScopeCommand.QueryWaveformPreamble,
            ScopeCommand.QueryWaveformData,
        ];

        // What `commands` lacks of Required, in the editor's order.
        public static IReadOnlyList<ScopeCommand> MissingIn(ScopeCommands commands) => DeepCaptureCommands.MissingIn(commands, DeepCaptureCommands.Required);

        // What `commands` lacks of `needed`.
        public static IReadOnlyList<ScopeCommand> MissingIn(ScopeCommands commands, IEnumerable<ScopeCommand> needed)
        {
            ArgumentNullException.ThrowIfNull(commands);

            return needed.Where(command => !commands.Has(command)).ToList();
        }

        // What is missing of Required, in words - null when nothing is: "Fill in "Read memory depth" and "Read sample rate"."
        public static string? Problem(ScopeCommands commands) => DeepCaptureCommands.Problem(commands, DeepCaptureCommands.Required);

        // What is missing of `needed`, in words - null when nothing is.
        public static string? Problem(ScopeCommands commands, IEnumerable<ScopeCommand> needed)
        {
            IReadOnlyList<ScopeCommand> missing = DeepCaptureCommands.MissingIn(commands, needed);

            if (missing.Count == 0)
            {
                return null;
            }

            List<string> names = missing.Select(command => $"\"{ScopeModelFields.Of(command).Label}\"").ToList();
            string listed = names.Count == 1 ? names[0] : string.Join(", ", names.Take(names.Count - 1)) + " and " + names[^1];

            return $"Fill in the command{(names.Count == 1 ? string.Empty : "s")} {listed}.";
        }
    }

    // ###########################################################################################
    // RIGOL'S COMMANDS - from the programming guides of the DS2000A and the DS1000Z, tried on the owner's DS2202A - WRITTEN INTO A MODEL
    // ONCE (owner decision, 2026-12-04: asked how far "no built-in commands" goes, "Every command" - "your model and every own model read
    // as Rigol DS get Rigol's commands written in once, visible and editable"). Never sent from here: they go into the model's values,
    // where the user sees them and may change them - at launch for a model of the user's own read as Rigol DS that has none of the
    // commands added in CRT 4.1 (DataManager), and as "Rigol DS" is chosen for one in the model editor. Only empty values are filled.
    // ###########################################################################################
    public static class RigolDsCommands
    {
        public static readonly IReadOnlyDictionary<ScopeCommand, string> Commands = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",
            [ScopeCommand.DrainErrorQueue] = ":SYSTem:ERRor?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = ":MEASure:STATistic:RESet",
            [ScopeCommand.QueryActiveTrigger] = ":TRIGger:STATus?",
            [ScopeCommand.Stop] = ":STOP",
            [ScopeCommand.Single] = ":SINGle",
            [ScopeCommand.ForceTrigger] = ":TFORce",
            [ScopeCommand.Run] = ":RUN",
            [ScopeCommand.QueryTriggerMode] = ":TRIGger:MODE?",
            [ScopeCommand.QueryTriggerLevel] = ":TRIGger:EDGe:LEVel?",
            [ScopeCommand.SetTriggerLevel] = ":TRIGger:EDGe:LEVel {0}",
            [ScopeCommand.QueryTriggerEdge] = ":TRIGger:EDGe:SLOPe?",
            [ScopeCommand.TriggerRisingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGe:SLOPe POSitive",
            [ScopeCommand.TriggerFallingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGe:SLOPe NEGative",
            [ScopeCommand.QueryPulseTrigger] = ":TRIGger:PULSe:WHEN?",
            [ScopeCommand.QueryPulseWidthLonger] = ":TRIGger:PULSe:LWIDth?",
            [ScopeCommand.QueryPulseWidthShorter] = ":TRIGger:PULSe:UWIDth?",
            [ScopeCommand.TriggerHighPulseLonger] = ":TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN PGReater;:TRIGger:PULSe:LWIDth {0}",
            [ScopeCommand.TriggerHighPulseShorter] = ":TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN PLESs;:TRIGger:PULSe:UWIDth {0}",
            [ScopeCommand.TriggerLowPulseLonger] = ":TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN NGReater;:TRIGger:PULSe:LWIDth {0}",
            [ScopeCommand.TriggerLowPulseShorter] = ":TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN NLESs;:TRIGger:PULSe:UWIDth {0}",
            [ScopeCommand.QueryPulseTriggerLevel] = ":TRIGger:PULSe:LEVel?",
            [ScopeCommand.SetPulseTriggerLevel] = ":TRIGger:PULSe:LEVel {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = ":TRIGger:EDGe:SOURce?",
            [ScopeCommand.EdgeTriggerOnChannel1] = ":TRIGger:EDGe:SOURce CHANnel1",
            [ScopeCommand.QueryPulseTriggerSource] = ":TRIGger:PULSe:SOURce?",
            [ScopeCommand.PulseTriggerOnChannel1] = ":TRIGger:PULSe:SOURce CHANnel1",
            [ScopeCommand.QueryTimeDiv] = ":TIMebase:SCALe?",
            [ScopeCommand.SetTimeDiv] = ":TIMebase:SCALe {0}",
            [ScopeCommand.QueryVoltsDiv] = ":CHANnel1:SCALe?",
            [ScopeCommand.SetVoltsDiv] = ":CHANnel1:SCALe {0}",

            // As every published Rigol model has it - never with a format after it, which leaves a DS2202A's port 5555 hanging.
            [ScopeCommand.DumpImage] = ":DISPLAY:DATA?",
            [ScopeCommand.QueryMemoryDepth] = ":ACQuire:MDEPth?",
            [ScopeCommand.SetMemoryDepth] = ":ACQuire:MDEPth {0}",
            [ScopeCommand.QuerySampleRate] = ":ACQuire:SRATe?",
            [ScopeCommand.QueryTriggerSweep] = ":TRIGger:SWEep?",
            [ScopeCommand.SetTriggerSweep] = ":TRIGger:SWEep {0}",
            [ScopeCommand.QueryTimeOffset] = ":TIMebase:OFFSet?",
            [ScopeCommand.QueryChannelShown] = ":CHANnel1:DISPlay?",
            [ScopeCommand.QueryChannelOffset] = ":CHANnel1:OFFSet?",
            [ScopeCommand.SetChannelOffset] = ":CHANnel1:OFFSet {0}",
            [ScopeCommand.QueryChannelCoupling] = ":CHANnel1:COUPling?",
            [ScopeCommand.QueryWaveformSource] = ":WAVeform:SOURce?",
            [ScopeCommand.SetWaveformSource] = ":WAVeform:SOURce {0}",
            [ScopeCommand.WaveformFromChannel1] = ":WAVeform:SOURce CHANnel1",
            [ScopeCommand.QueryWaveformMode] = ":WAVeform:MODE?",
            [ScopeCommand.SetWaveformMode] = ":WAVeform:MODE {0}",
            [ScopeCommand.WaveformFromScreen] = ":WAVeform:MODE NORMal",
            [ScopeCommand.WaveformFromMemory] = ":WAVeform:MODE RAW",
            [ScopeCommand.QueryWaveformFormat] = ":WAVeform:FORMat?",
            [ScopeCommand.SetWaveformFormat] = ":WAVeform:FORMat {0}",
            [ScopeCommand.WaveformAsBytes] = ":WAVeform:FORMat BYTE",
            [ScopeCommand.QueryWaveformStart] = ":WAVeform:STARt?",
            [ScopeCommand.SetWaveformStart] = ":WAVeform:STARt {0}",
            [ScopeCommand.QueryWaveformStop] = ":WAVeform:STOP?",
            [ScopeCommand.SetWaveformStop] = ":WAVeform:STOP {0}",
            [ScopeCommand.QueryWaveformPreamble] = ":WAVeform:PREamble?",
            [ScopeCommand.QueryWaveformData] = ":WAVeform:DATA?",
            [ScopeCommand.QueryCounterSource] = ":MEASure:COUNter:SOURce?",
            [ScopeCommand.QueryCounterValue] = ":MEASure:COUNter:VALue?",
        };

        // The commands CRT 4.1 added - a model with none of them was made before, and is filled once.
        public static IReadOnlyList<ScopeCommand> AddedInFourOne { get; } = [.. ScopeTriggerTypes.All, .. DeepCaptureCommands.All];

        // ###########################################################################################
        // `model` with Rigol's commands in its empty values - only when it is read as Rigol DS and has none of the commands CRT 4.1 added;
        // the very same row otherwise, so a model filled once, or changed since, is left as it is.
        // ###########################################################################################
        public static MainDocument.OscilloscopeRow FilledOnce(MainDocument.OscilloscopeRow model)
        {
            ArgumentNullException.ThrowIfNull(model);

            bool readAsRigolDs = string.Equals(WaveformFamilies.Find(model.WaveformReading), WaveformFamilies.RigolDs, StringComparison.Ordinal);

            if (!readAsRigolDs || RigolDsCommands.AddedInFourOne.Any(command => ScopeModelFields.Of(command).Get(model).Trim().Length > 0))
            {
                return model;
            }

            return RigolDsCommands.Filled(model);
        }

        // `model` with Rigol's commands in every empty value - what FilledOnce writes, and a test's Rigol.
        public static MainDocument.OscilloscopeRow Filled(MainDocument.OscilloscopeRow model) =>
            OscilloscopeModelRules.With(model, copy =>
            {
                foreach ((ScopeCommand command, string text) in RigolDsCommands.Commands)
                {
                    ScopeModelField field = ScopeModelFields.Of(command);

                    if (field.Get(copy).Trim().Length == 0)
                    {
                        field.Set(copy, text);
                    }
                }
            });
    }
}
