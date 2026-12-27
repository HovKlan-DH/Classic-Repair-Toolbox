using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // KEYSIGHT'S (AGILENT'S) INFINIIVISION SERIES - the 2000 X, the 6000 X and the older 6000 Series (6000L) - read as their
    // Programmer's Guides say (2000 X-Series v02.60, 6000 X-Series v07.50, 6000 Series v06.00). NOT TRIED ON A SCOPE: written from the
    // guides and held to a simulated one (the tests' SimulatedKeysight) - "Test deep capture" on a person's own scope is its proof.
    //
    // What differs from Rigol's, and how it is read:
    //
    //   - ITS POINTS' SCALE is Rigol's ten numbers - Rigol took them from here - but for the y origin, which is the VOLTS at the middle
    //     of the screen where Rigol's is a number of codes: "voltage = [(data value - yreference) * yincrement] + yorigin". Turned into
    //     Rigol's (WaveformPreamble) by its y increment.
    //   - NO TRIGGER STATUS IN A WORD. The model's "Trigger state" is three questions - ":OPERegister:CONDition?;:TER?;:TRIGger:SWEep?"
    //     - each asked on its own: the operation register's Run bit (8) clear is stopped; running, the trigger event register's 1 is
    //     triggered (it is cleared by reading, so it says whether a trigger came since the last look); else it runs on its own in
    //     sweep AUTO, and waits in NORMal. Never asked faster than every 100 ms while a single acquisition waits (StatusLookEvery):
    //     the 6000 X guide warns that a scope polled faster "SHOULD trigger, but it sits there with the Single hard key ... lit yellow".
    //     The triggers from before a capture are in that register too, so the scope is stopped and asked once before it is armed
    //     (DeepMemoryReader.ForgetTriggerSeenAsync). Whether the AUTO sweep's own triggers count as events no guide says, for whoever
    //     tries it on a scope: where they do, a steady pin reads as triggered on the live screen.
    //   - THE MEMORY DEPTH CANNOT BE SET (":ACQuire:POINts?" is a question only), and THE MEMORY COMES WHOLE IN ONE ANSWER - there is
    //     no start point - and only while stopped. So a capture sets no depth, reads the record the scope has in one block, and takes
    //     what it wants from that (SetsDepth, ReadsInParts). The waveform reader's "stop" stands for HOW MANY points it sends
    //     (":WAVeform:POINts"), which a capture raises and puts back: "Waveform from memory" asks for as many as the depth CRT picked
    //     of the model's "Memory depths" ("{0}") - which are therefore numbers ":WAVeform:POINts" takes, 100k, 200k, 500k, 1M and so
    //     on - and the scope sends that many, or every point it has when it has fewer.
    //   - CHANNEL 1'S OFFSET is "the value that is represented at center screen" - the opposite sign of Rigol's, where it is how far
    //     0 V stands from the middle. Read and written with its sign turned.
    //   - A PULSE TRIGGER is its "glitch" trigger, said in two answers - its polarity and its qualifier - read as Rigol's one word.
    //   - 32 codes a division (256 over the screen's 8), 10 divisions across. ITS LOWEST CODE IS 1, "clipped low" - 0 is a hole in the
    //     data - where Rigol's is 0, which a screen cut off at its foot is told by (ScreenClipping): so 1 is read as 0 (CodesOf).
    //
    // Left as they are, and not put back: ":WAVeform:UNSigned" (set to 1 - its bytes are then Rigol's unsigned ones). Its time base
    // must be the main one and its acquire type normal for the memory to be sent, which CRT does not set.
    // ###########################################################################################
    public sealed class KeysightFamily : WaveformFamily
    {
        public static readonly KeysightFamily Instance = new();

        public const string FamilyName = "Keysight InfiniiVision";

        // The operation status condition register's "Run" bit: "The oscilloscope is running (not stopped)."
        private const int RunBit = 8;

        private KeysightFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Keysight's InfiniiVision series";

        public override bool SetsDepth => false;

        public override bool ReadsInParts => false;

        public override (double Least, double Most) CodesPerDivision => (30.5, 33.5);

        public override TimeSpan StatusLookEvery => TimeSpan.FromMilliseconds(100);

        // The trigger event register is cleared by reading it.
        public override bool TriggeredIsSeenOnce => true;

        // Rigol's, less what these scopes have no command for: the depth set, and where in the memory a read starts.
        public override IReadOnlyList<ScopeCommand> Required { get; } =
        [
            .. DeepCaptureCommands.Required.Except([ScopeCommand.SetMemoryDepth, ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart]),
        ];

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",
            [ScopeCommand.DrainErrorQueue] = ":SYSTem:ERRor?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = ":MEASure:STATistics:RESet",
            [ScopeCommand.QueryActiveTrigger] = ":OPERegister:CONDition?;:TER?;:TRIGger:SWEep?",
            [ScopeCommand.Stop] = ":STOP",
            [ScopeCommand.Single] = ":SINGle",
            [ScopeCommand.ForceTrigger] = ":TRIGger:FORCe",
            [ScopeCommand.Run] = ":RUN",
            [ScopeCommand.QueryTriggerMode] = ":TRIGger:MODE?",
            [ScopeCommand.QueryTriggerLevel] = ":TRIGger:EDGE:LEVel?",
            [ScopeCommand.SetTriggerLevel] = ":TRIGger:EDGE:LEVel {0}",
            [ScopeCommand.QueryTriggerEdge] = ":TRIGger:EDGE:SLOPe?",
            [ScopeCommand.TriggerRisingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGE:SLOPe POSitive",
            [ScopeCommand.TriggerFallingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGE:SLOPe NEGative",
            [ScopeCommand.QueryPulseTrigger] = ":TRIGger:GLITch:POLarity?;:TRIGger:GLITch:QUALifier?",
            [ScopeCommand.QueryPulseWidthLonger] = ":TRIGger:GLITch:GREaterthan?",
            [ScopeCommand.QueryPulseWidthShorter] = ":TRIGger:GLITch:LESSthan?",
            [ScopeCommand.TriggerHighPulseLonger] =
                ":TRIGger:MODE GLITch;:TRIGger:GLITch:POLarity POSitive;:TRIGger:GLITch:QUALifier GREaterthan;:TRIGger:GLITch:GREaterthan {0}",
            [ScopeCommand.TriggerHighPulseShorter] =
                ":TRIGger:MODE GLITch;:TRIGger:GLITch:POLarity POSitive;:TRIGger:GLITch:QUALifier LESSthan;:TRIGger:GLITch:LESSthan {0}",
            [ScopeCommand.TriggerLowPulseLonger] =
                ":TRIGger:MODE GLITch;:TRIGger:GLITch:POLarity NEGative;:TRIGger:GLITch:QUALifier GREaterthan;:TRIGger:GLITch:GREaterthan {0}",
            [ScopeCommand.TriggerLowPulseShorter] =
                ":TRIGger:MODE GLITch;:TRIGger:GLITch:POLarity NEGative;:TRIGger:GLITch:QUALifier LESSthan;:TRIGger:GLITch:LESSthan {0}",
            [ScopeCommand.QueryPulseTriggerLevel] = ":TRIGger:GLITch:LEVel?",
            [ScopeCommand.SetPulseTriggerLevel] = ":TRIGger:GLITch:LEVel {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = ":TRIGger:EDGE:SOURce?",
            [ScopeCommand.EdgeTriggerOnChannel1] = ":TRIGger:EDGE:SOURce CHANnel1",
            [ScopeCommand.QueryPulseTriggerSource] = ":TRIGger:GLITch:SOURce?",
            [ScopeCommand.PulseTriggerOnChannel1] = ":TRIGger:GLITch:SOURce CHANnel1",
            [ScopeCommand.QueryTimeDiv] = ":TIMebase:SCALe?",
            [ScopeCommand.SetTimeDiv] = ":TIMebase:SCALe {0}",
            [ScopeCommand.QueryVoltsDiv] = ":CHANnel1:SCALe?",
            [ScopeCommand.SetVoltsDiv] = ":CHANnel1:SCALe {0}",

            // With its format: asked without one, the older 6000 Series sends a memory of traces and no picture.
            [ScopeCommand.DumpImage] = ":DISPlay:DATA? PNG",
            [ScopeCommand.QueryMemoryDepth] = ":ACQuire:POINts?",
            [ScopeCommand.QuerySampleRate] = ":ACQuire:SRATe?",
            [ScopeCommand.QueryTriggerSweep] = ":TRIGger:SWEep?",
            [ScopeCommand.SetTriggerSweep] = ":TRIGger:SWEep {0}",
            [ScopeCommand.QueryTimeOffset] = ":TIMebase:POSition?",
            [ScopeCommand.QueryChannelShown] = ":CHANnel1:DISPlay?",
            [ScopeCommand.QueryChannelOffset] = ":CHANnel1:OFFSet?",
            [ScopeCommand.SetChannelOffset] = ":CHANnel1:OFFSet {0}",
            [ScopeCommand.QueryChannelCoupling] = ":CHANnel1:COUPling?",
            [ScopeCommand.QueryWaveformSource] = ":WAVeform:SOURce?",
            [ScopeCommand.SetWaveformSource] = ":WAVeform:SOURce {0}",
            [ScopeCommand.WaveformFromChannel1] = ":WAVeform:SOURce CHANnel1",
            [ScopeCommand.QueryWaveformMode] = ":WAVeform:POINts:MODE?",
            [ScopeCommand.SetWaveformMode] = ":WAVeform:POINts:MODE {0}",
            [ScopeCommand.WaveformFromScreen] = ":WAVeform:POINts:MODE NORMal",
            // "{0}" is how many points a capture asks for (ScopeCommands.WaveformFromMemory) - one of the model's "Memory depths".
            [ScopeCommand.WaveformFromMemory] = ":WAVeform:POINts:MODE RAW;:WAVeform:POINts {0}",
            [ScopeCommand.QueryWaveformFormat] = ":WAVeform:FORMat?",
            [ScopeCommand.SetWaveformFormat] = ":WAVeform:FORMat {0}",
            [ScopeCommand.WaveformAsBytes] = ":WAVeform:FORMat BYTE;:WAVeform:UNSigned 1",
            [ScopeCommand.QueryWaveformStop] = ":WAVeform:POINts?",
            [ScopeCommand.SetWaveformStop] = ":WAVeform:POINts {0}",
            [ScopeCommand.QueryWaveformPreamble] = ":WAVeform:PREamble?",
            [ScopeCommand.QueryWaveformData] = ":WAVeform:DATA?",
        };

        public override string Read(ScopeCommand query, string answer)
        {
            string text = (answer ?? string.Empty).Trim();
            string[] parts = [.. text.Split(';').Select(part => part.Trim())];

            switch (query)
            {
                case ScopeCommand.QueryActiveTrigger:
                    return KeysightFamily.StatusOf(parts) ?? text;

                case ScopeCommand.QueryTriggerMode:
                    return ScopeAnswers.Is(text, "GLIT", "GLITCH") ? ScopeAnswers.Pulse : text;

                case ScopeCommand.QueryPulseTrigger:
                    return KeysightFamily.PulseOf(parts) ?? text;

                case ScopeCommand.QueryChannelOffset:
                    return ScopeAnswers.Negated(text);

                case ScopeCommand.QueryWaveformPreamble:
                    return KeysightFamily.PreambleOf(text) ?? text;

                default:
                    return text;
            }
        }

        public override string Write(ScopeCommand set, string value) =>
            set == ScopeCommand.SetChannelOffset ? ScopeAnswers.Negated(value) : value;

        // ###########################################################################################
        // The trigger's status as Rigol says it, from the operation register's condition, the trigger event register and the sweep -
        // null where the first is no number. With the register alone it is stopped or running, no more.
        // ###########################################################################################
        internal static string? StatusOf(IReadOnlyList<string> parts)
        {
            if (parts.Count == 0 || !ScopeAnswers.TryNumber(parts[0], prefixedByItself: false, out double condition))
            {
                return null;
            }

            if (((int)condition & RunBit) == 0)
            {
                return ScopeAnswers.Stopped;
            }

            if (parts.Count < 2)
            {
                return ScopeAnswers.Running;
            }

            if (ScopeAnswers.TryNumber(parts[1], prefixedByItself: false, out double triggered) && triggered != 0)
            {
                return ScopeAnswers.Triggered;
            }

            return parts.Count > 2 && ScopeAnswers.Is(parts[2], "AUTO") ? ScopeAnswers.OnItsOwn : ScopeAnswers.Waiting;
        }

        // ###########################################################################################
        // "0x01: Clipped low" as the lowest code there is - its other end, 0xFF, is Rigol's too: less than a code's worth of volts off. And
        // "0x00: Hole", a point nothing was measured at, as the point before it - the first ones as the first that was measured - or a
        // hole read as the lowest code, and a trace with a few as one cut off at the screen's foot (code review, 2026-12-23). No points
        // where nothing at all was measured. In place: up to four million of them.
        // ###########################################################################################
        protected override byte[] CodesOf(byte[] payload)
        {
            ArgumentNullException.ThrowIfNull(payload);

            int first = payload.AsSpan().IndexOfAnyExcept((byte)0);

            if (first < 0)
            {
                return [];
            }

            payload.AsSpan(0, first).Fill(payload[first]);

            for (int i = first + 1; i < payload.Length; i++)
            {
                if (payload[i] == 0)
                {
                    payload[i] = payload[i - 1];
                }
            }

            payload.AsSpan().Replace((byte)1, byte.MinValue);
            return payload;
        }

        // A glitch trigger's polarity and qualifier as Rigol's one word - null for one in a range of widths, or an answer that is none.
        internal static string? PulseOf(IReadOnlyList<string> parts)
        {
            if (parts.Count < 2)
            {
                return null;
            }

            bool? high = ScopeAnswers.Is(parts[0], "POS", "POSITIVE") ? true : ScopeAnswers.Is(parts[0], "NEG", "NEGATIVE") ? false : null;
            bool? longer = ScopeAnswers.Is(parts[1], "GRE", "GREATERTHAN") ? true : ScopeAnswers.Is(parts[1], "LESS", "LESSTHAN") ? false : null;

            return high is bool isHigh && longer is bool isLonger ? ScopeAnswers.PulseOf(isHigh, isLonger) : null;
        }

        // ###########################################################################################
        // The ten numbers with the y origin as Rigol has it: volts = (code - y reference) x y increment + y origin, so Rigol's origin -
        // a number of codes taken off - is minus the volts over the increment. Null for an answer that is not ten numbers.
        // ###########################################################################################
        internal static string? PreambleOf(string answer)
        {
            string[] parts = answer.Split(',');
            if (parts.Length != 10)
            {
                return null;
            }

            var values = new double[10];
            for (int i = 0; i < parts.Length; i++)
            {
                if (!double.TryParse(parts[i].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out values[i]) || !double.IsFinite(values[i]))
                {
                    return null;
                }
            }

            if (values[7] <= 0)
            {
                return null;
            }

            values[8] = -values[8] / values[7];
            return string.Join(",", values.Select(value => value.ToString("R", CultureInfo.InvariantCulture)));
        }
    }
}
