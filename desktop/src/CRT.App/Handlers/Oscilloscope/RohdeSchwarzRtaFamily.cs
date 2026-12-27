using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // ROHDE & SCHWARZ'S RTA4000 (and the RTB2000 and RTM3000 of the same command set), read as its User Manual says (v11, firmware
    // 1.7xx). NOT TRIED ON A SCOPE: written from the manual and held to a simulated one (the tests' SimulatedRohdeSchwarzRta) - "Test
    // deep capture" on a person's own scope is its proof.
    //
    // What differs from Rigol's, and how it is read:
    //
    //   - ITS POINTS' SCALE IS FIVE ANSWERS: "CHANnel1:DATA:HEADer?" (the first and the last point's time, how many points, values a
    //     point) and the first point's time, the time between two, the volts of byte 0 and the volts a code - the model's "Read
    //     waveform scale" asks all five, each on its own, and they are read as Rigol's ten numbers: volts = y origin + y increment x
    //     byte (the manual), so Rigol's y origin - a number of codes taken off - is minus the one over the other.
    //   - NO READ RANGE AND NO WAVEFORM CHANNEL OR MODE TO ASK: the channel is in each command's name, and which points come is
    //     "CHANnel1:DATA:POINts DEFault" (the screen's) or "MAXimum" (the memory's, only while stopped) - asked back it answers a NUMBER
    //     of points, never the word. So the whole memory comes in ONE answer (ReadsInParts), and after a capture the reader goes back
    //     to the screen's points by the model's "Waveform from screen" (DeepMemoryReader.RangeAndModeAsync).
    //   - THE TRIGGER'S STATUS IS THREE ANSWERS - "ACQuire:STATe?" (RUN, STOP, COMPlete, BREak), the operation register's "waiting
    //     for trigger" bit (8) and the trigger mode: running and waiting is "AUTO" in the automatic mode - it triggers by itself -
    //     and "WAIT" in the normal one; running and not waiting is triggered.
    //   - THE MEMORY DEPTH IS A NUMBER, OR AUTOMATIC: "ACQuire:POINts <n>" turns the automatic record length off, so "Read memory depth"
    //     asks both - "ACQuire:POINts:AUTomatic?" and "ACQuire:POINts?" - an automatic one reads "AUTO", and "Set memory depth" is
    //     written "ACQuire:POINts{0}": a number goes in as " 100000", and "AUTO" as ":AUTomatic ON" (Write), which puts back what
    //     was found.
    //   - CHANNEL 1'S OFFSET is the volts in the middle of the screen, less its position in divisions times the scale - the opposite
    //     sign of Rigol's. "Read channel 1 offset" asks the offset, the position and the scale; "Set channel 1 offset" sets the
    //     position to 0 and the offset to what the middle shall show, which looks the same on the screen.
    //   - A PULSE TRIGGER is its "width" trigger, said in two answers - polarity, and SHORter or LONGer - with ONE width for both, and
    //     the edge trigger's own level; a trigger's channel reads "CH1".
    //   - 8-bit points unsigned, 25 codes a division by the manual's example (the middle of the screen at 127.5); 12 divisions across.
    //
    // Not set by CRT, and to be right on the scope: "ACQuire:NSINgle:COUNt" 1 (one acquisition a "SINGle"), and the time reference
    // in the middle (50 %), where "TIMebase:POSition" is the time in the middle of the screen.
    // ###########################################################################################
    public sealed class RohdeSchwarzRtaFamily : WaveformFamily
    {
        public static readonly RohdeSchwarzRtaFamily Instance = new();

        public const string FamilyName = "Rohde & Schwarz RTA";

        // The operation status register's "WTRigger" bit: "This bit is set while the instrument is waiting for the trigger."
        private const int WaitingForTriggerBit = 8;

        private RohdeSchwarzRtaFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Rohde & Schwarz's RTA, RTB and RTM series";

        public override bool ReadsInParts => false;

        // 25 by the manual's own example; 32 should its 8-bit range span the 8 divisions its volts range is given for.
        public override (double Least, double Most) CodesPerDivision => (24.5, 32.5);

        // Rigol's, less what these scopes have no command for: the waveform reader's channel, its mode asked and set back, and a read range.
        public override IReadOnlyList<ScopeCommand> Required { get; } =
        [
            .. DeepCaptureCommands.Required.Except(
            [
                ScopeCommand.QueryWaveformSource, ScopeCommand.SetWaveformSource, ScopeCommand.WaveformFromChannel1,
                ScopeCommand.QueryWaveformMode, ScopeCommand.SetWaveformMode,
                ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart, ScopeCommand.QueryWaveformStop, ScopeCommand.SetWaveformStop,
            ]),
        ];

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",
            [ScopeCommand.DrainErrorQueue] = "SYSTem:ERRor?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = "MEASurement1:STATistics:RESet",
            [ScopeCommand.QueryActiveTrigger] = "ACQuire:STATe?;:STATus:OPERation:CONDition?;:TRIGger:A:MODE?",
            [ScopeCommand.Stop] = "STOP",
            [ScopeCommand.Single] = "SINGle",
            [ScopeCommand.ForceTrigger] = "*TRG",
            [ScopeCommand.Run] = "RUN",
            [ScopeCommand.QueryTriggerMode] = "TRIGger:A:TYPE?",
            [ScopeCommand.QueryTriggerLevel] = "TRIGger:A:LEVel1?",
            [ScopeCommand.SetTriggerLevel] = "TRIGger:A:LEVel1 {0}",
            [ScopeCommand.QueryTriggerEdge] = "TRIGger:A:EDGE:SLOPe?",
            [ScopeCommand.TriggerRisingEdge] = "TRIGger:A:TYPE EDGE;:TRIGger:A:EDGE:SLOPe POSitive",
            [ScopeCommand.TriggerFallingEdge] = "TRIGger:A:TYPE EDGE;:TRIGger:A:EDGE:SLOPe NEGative",
            [ScopeCommand.QueryPulseTrigger] = "TRIGger:A:WIDTh:POLarity?;:TRIGger:A:WIDTh:RANGe?",
            [ScopeCommand.QueryPulseWidthLonger] = "TRIGger:A:WIDTh:WIDTh?",
            [ScopeCommand.QueryPulseWidthShorter] = "TRIGger:A:WIDTh:WIDTh?",
            [ScopeCommand.TriggerHighPulseLonger] =
                "TRIGger:A:TYPE WIDTh;:TRIGger:A:WIDTh:POLarity POSitive;:TRIGger:A:WIDTh:RANGe LONGer;:TRIGger:A:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerHighPulseShorter] =
                "TRIGger:A:TYPE WIDTh;:TRIGger:A:WIDTh:POLarity POSitive;:TRIGger:A:WIDTh:RANGe SHORter;:TRIGger:A:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerLowPulseLonger] =
                "TRIGger:A:TYPE WIDTh;:TRIGger:A:WIDTh:POLarity NEGative;:TRIGger:A:WIDTh:RANGe LONGer;:TRIGger:A:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerLowPulseShorter] =
                "TRIGger:A:TYPE WIDTh;:TRIGger:A:WIDTh:POLarity NEGative;:TRIGger:A:WIDTh:RANGe SHORter;:TRIGger:A:WIDTh:WIDTh {0}",
            [ScopeCommand.QueryPulseTriggerLevel] = "TRIGger:A:LEVel1?",
            [ScopeCommand.SetPulseTriggerLevel] = "TRIGger:A:LEVel1 {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = "TRIGger:A:SOURce?",
            [ScopeCommand.EdgeTriggerOnChannel1] = "TRIGger:A:SOURce CH1",
            [ScopeCommand.QueryPulseTriggerSource] = "TRIGger:A:SOURce?",
            [ScopeCommand.PulseTriggerOnChannel1] = "TRIGger:A:SOURce CH1",
            [ScopeCommand.QueryTimeDiv] = "TIMebase:SCALe?",
            [ScopeCommand.SetTimeDiv] = "TIMebase:SCALe {0}",
            [ScopeCommand.QueryVoltsDiv] = "CHANnel1:SCALe?",
            [ScopeCommand.SetVoltsDiv] = "CHANnel1:SCALe {0}",
            [ScopeCommand.DumpImage] = "HCOPy:DATA?",
            [ScopeCommand.QueryMemoryDepth] = "ACQuire:POINts:AUTomatic?;:ACQuire:POINts?",
            [ScopeCommand.SetMemoryDepth] = "ACQuire:POINts{0}",
            [ScopeCommand.QuerySampleRate] = "ACQuire:SRATe?",
            [ScopeCommand.QueryTriggerSweep] = "TRIGger:A:MODE?",
            [ScopeCommand.SetTriggerSweep] = "TRIGger:A:MODE {0}",
            [ScopeCommand.QueryTimeOffset] = "TIMebase:POSition?",
            [ScopeCommand.QueryChannelShown] = "CHANnel1:STATe?",
            [ScopeCommand.QueryChannelOffset] = "CHANnel1:OFFSet?;:CHANnel1:POSition?;:CHANnel1:SCALe?",
            [ScopeCommand.SetChannelOffset] = "CHANnel1:POSition 0;:CHANnel1:OFFSet {0}",
            [ScopeCommand.QueryChannelCoupling] = "CHANnel1:COUPling?",
            [ScopeCommand.WaveformFromScreen] = "CHANnel1:DATA:POINts DEFault",
            [ScopeCommand.WaveformFromMemory] = "CHANnel1:DATA:POINts MAXimum",
            [ScopeCommand.QueryWaveformFormat] = "FORMat?",
            [ScopeCommand.SetWaveformFormat] = "FORMat {0}",
            [ScopeCommand.WaveformAsBytes] = "FORMat UINT,8",
            [ScopeCommand.QueryWaveformPreamble] =
                "CHANnel1:DATA:HEADer?;:CHANnel1:DATA:XORigin?;:CHANnel1:DATA:XINCrement?;:CHANnel1:DATA:YORigin?;:CHANnel1:DATA:YINCrement?",
            [ScopeCommand.QueryWaveformData] = "CHANnel1:DATA?",
        };

        public override string Read(ScopeCommand query, string answer)
        {
            string text = (answer ?? string.Empty).Trim();
            string[] parts = [.. text.Split(';').Select(part => part.Trim())];

            switch (query)
            {
                case ScopeCommand.QueryActiveTrigger:
                    return RohdeSchwarzRtaFamily.StatusOf(parts) ?? text;

                case ScopeCommand.QueryTriggerMode:
                    return RohdeSchwarz.TriggerTypeOf(text);

                case ScopeCommand.QueryPulseTrigger:
                    return RohdeSchwarz.PulseOf(parts) ?? text;

                case ScopeCommand.QueryEdgeTriggerSource:
                case ScopeCommand.QueryPulseTriggerSource:
                    return RohdeSchwarz.ChannelOf(text);

                case ScopeCommand.QueryMemoryDepth:
                    return RohdeSchwarz.DepthOf(parts) ?? text;

                case ScopeCommand.QueryChannelOffset:
                    return RohdeSchwarz.OffsetOf(parts) ?? text;

                case ScopeCommand.QueryChannelCoupling:
                    return RohdeSchwarz.CouplingOf(text);

                case ScopeCommand.QueryWaveformPreamble:
                    return RohdeSchwarzRtaFamily.PreambleOf(parts) ?? text;

                default:
                    return text;
            }
        }

        public override string Write(ScopeCommand set, string value) => set switch
        {
            ScopeCommand.SetChannelOffset => ScopeAnswers.Negated(value),
            ScopeCommand.SetMemoryDepth => ScopeAnswers.Is(value, RohdeSchwarz.Automatic) ? ":AUTomatic ON" : " " + value.Trim(),
            _ => value,
        };

        // ###########################################################################################
        // The trigger's status as Rigol says it, from the acquisition's state, the operation register's condition and the trigger
        // mode - null for a state that is none of the manual's. With the state alone it is stopped or running, no more.
        // ###########################################################################################
        internal static string? StatusOf(IReadOnlyList<string> parts)
        {
            string state = parts.Count > 0 ? parts[0].ToUpperInvariant() : string.Empty;

            if (state.StartsWith("STOP", StringComparison.Ordinal) || state.StartsWith("COMP", StringComparison.Ordinal)
                || state.StartsWith("BRE", StringComparison.Ordinal))
            {
                return ScopeAnswers.Stopped;
            }

            if (!state.StartsWith("RUN", StringComparison.Ordinal))
            {
                return null;
            }

            if (parts.Count < 2 || !ScopeAnswers.TryNumber(parts[1], prefixedByItself: false, out double condition))
            {
                return ScopeAnswers.Running;
            }

            if (((int)condition & WaitingForTriggerBit) == 0)
            {
                return ScopeAnswers.Triggered;
            }

            return parts.Count > 2 && ScopeAnswers.Is(parts[2], "AUTO") ? ScopeAnswers.OnItsOwn : ScopeAnswers.Waiting;
        }

        // ###########################################################################################
        // The header - first time, last time, points, values a point - and the first point's time, the time between two, the volts of
        // byte 0 and the volts a code, as Rigol's ten numbers. Null for anything else, or for more than one value a point (an
        // envelope's pairs, which CRT does not read).
        // ###########################################################################################
        internal static string? PreambleOf(IReadOnlyList<string> parts)
        {
            if (parts.Count != 5)
            {
                return null;
            }

            string[] header = parts[0].Split(',');
            var numbers = new double[4];

            for (int i = 0; i < numbers.Length; i++)
            {
                if (!double.TryParse(parts[i + 1], NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[i]) || !double.IsFinite(numbers[i]))
                {
                    return null;
                }
            }

            (double xOrigin, double xIncrement, double yOrigin, double yIncrement) = (numbers[0], numbers[1], numbers[2], numbers[3]);

            if (header.Length != 4
                || !double.TryParse(header[2], NumberStyles.Float, CultureInfo.InvariantCulture, out double points)
                || !double.TryParse(header[3], NumberStyles.Float, CultureInfo.InvariantCulture, out double valuesAPoint)
                || points < 0 || points > int.MaxValue || valuesAPoint != 1 || !(xIncrement > 0) || !(yIncrement > 0))
            {
                return null;
            }

            return ScopeAnswers.Preamble((long)points, xIncrement, xOrigin, 0, yIncrement, -yOrigin / yIncrement, 0);
        }
    }

    // ###########################################################################################
    // What Rohde & Schwarz's scopes answer alike, whatever the series - words in their short form ("Text (character data) is returned
    // in the short form"), taken by how they start.
    // ###########################################################################################
    internal static class RohdeSchwarz
    {
        // A memory depth the scope picks by itself, as CRT says it - and as Rigol's ":ACQuire:MDEPth?" does.
        public const string Automatic = "AUTO";

        // "WIDT" - the width trigger - is a pulse trigger; any other type as the scope says it.
        public static string TriggerTypeOf(string answer) =>
            answer.StartsWith("WIDT", StringComparison.OrdinalIgnoreCase) ? ScopeAnswers.Pulse : answer;

        // A width trigger's polarity and range as Rigol's one word - null for one within or outside a range, or an answer that is none.
        public static string? PulseOf(IReadOnlyList<string> parts)
        {
            if (parts.Count < 2)
            {
                return null;
            }

            bool? high = Starts(parts[0], "POS") ? true : Starts(parts[0], "NEG") ? false : null;
            bool? longer = Starts(parts[1], "LONG") ? true : Starts(parts[1], "SHOR") ? false : null;

            return high is bool isHigh && longer is bool isLonger ? ScopeAnswers.PulseOf(isHigh, isLonger) : null;
        }

        // "CH1" or "C1" is channel 1 as Rigol says it, "CHAN1" - any other source as the scope says it.
        public static string ChannelOf(string answer)
        {
            string text = answer.Trim().ToUpperInvariant();
            string digits = text.StartsWith("CH", StringComparison.Ordinal) ? text[2..] : text.StartsWith('C') ? text[1..] : string.Empty;

            return digits.Length == 1 && char.IsAsciiDigit(digits[0]) ? "CHAN" + digits : answer.Trim();
        }

        // ###########################################################################################
        // Whether the depth is automatic, and the depth - "AUTO" for an automatic one, else the number of points. With one answer, that
        // answer as a number. Null where it is none.
        // ###########################################################################################
        public static string? DepthOf(IReadOnlyList<string> parts)
        {
            if (parts.Count == 0)
            {
                return null;
            }

            if (parts.Count > 1 && (ScopeAnswers.Is(parts[0], "1", "ON") || Starts(parts[0], "AUTO")))
            {
                return Automatic;
            }

            return ScopeAnswers.TryNumber(parts[^1], prefixedByItself: false, out double points)
                ? points.ToString("R", CultureInfo.InvariantCulture)
                : null;
        }

        // ###########################################################################################
        // The offset, the position in divisions and the volts a division, as how far 0 V stands from the middle of the screen: the
        // middle shows offset - position x scale volts, and Rigol's offset is minus that. With the offset alone, minus the offset.
        // ###########################################################################################
        public static string? OffsetOf(IReadOnlyList<string> parts)
        {
            if (parts.Count == 0 || !ScopeAnswers.TryNumber(parts[0], prefixedByItself: false, out double offset))
            {
                return null;
            }

            double middle = offset;

            if (parts.Count >= 3
                && ScopeAnswers.TryNumber(parts[1], prefixedByItself: false, out double position)
                && ScopeAnswers.TryNumber(parts[2], prefixedByItself: false, out double scale))
            {
                middle = offset - (position * scale);
            }

            return (middle == 0 ? 0 : -middle).ToString("R", CultureInfo.InvariantCulture);
        }

        // "DCLimit" and "DC" are DC, "ACLimit" AC - anything else as the scope says it.
        public static string CouplingOf(string answer) =>
            Starts(answer, "DC") ? "DC" : Starts(answer, "AC") ? "AC" : answer.Trim();

        private static bool Starts(string answer, string with) => answer.Trim().StartsWith(with, StringComparison.OrdinalIgnoreCase);
    }
}
