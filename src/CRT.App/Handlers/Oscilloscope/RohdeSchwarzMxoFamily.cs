using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // ROHDE & SCHWARZ'S MXO 4, read as its User Manual says (v20, firmware 2.11). NOT TRIED ON A SCOPE: written from the manual and
    // held to a simulated one (the tests' SimulatedRohdeSchwarzMxo) - "Test deep capture" on a person's own scope is its proof.
    //
    // What differs from Rigol's, and how it is read:
    //
    //   - ITS POINTS COME AS VOLTS. The manual has no formula from its integer formats to volts - "If you need physical data ... use
    //     the floating point formats (REAL)" - so "Waveform as bytes" asks for REAL,32, four bytes a point, and THIS turns them into
    //     the 8-bit codes CRT keeps: 25 codes a division round the middle of the screen at 128, by the volts a division and channel
    //     1's offset as they were when the scale was last asked (kept per connection) - so codes and scale always agree, and a
    //     point further than 5.1 divisions from the middle is cut off there, as on any scope.
    //   - ITS SCALE IS THE HEADER ALONE ("CHANnel1:DATA:HEADer?": the first and the last point's time, how many points, values a
    //     point) - the volts' half of it is made here from the model's "Read V/DIV" and "Read channel 1 offset", asked after it.
    //   - A PART OF THE MEMORY IS ASKED FOR WITH THE QUESTION ITSELF: "CHANnel1:DATA:VALues? <points to skip>,<points>" - there is
    //     no read range to set, and none to put back.
    //   - THERE ARE NO "SCREEN'S POINTS": what is read is the acquisition's whole record, 10 million points in its automatic mode. So
    //     while the live screen is read the record is kept at ScreenPoints by the model's "Set memory depth", and set back as found
    //     after (PrepareScreenAsync) - and a capture of a round sets its depth every time, the short record again after it
    //     (ScreenIsTheRecord). THE SCOPE'S OWN SCREEN THEREFORE SHOWS THAT SHORT RECORD while CRT's live screen is open.
    //   - THE TRIGGER'S STATUS is the operation register's condition - measuring (16), waiting for the trigger (32), triggered (64);
    //     the manual's example of a single acquisition reads 16, 48, 112, then 96 - and the trigger mode: no longer measuring is
    //     stopped, triggered is "TD", waiting is "AUTO" in the automatic and free-running modes and "WAIT" in the normal one.
    //   - THE MEMORY DEPTH IS A NUMBER ONLY IN ITS MANUAL MODE: "Read memory depth" asks the mode and the number, an automatic one
    //     reads "AUTO", and "Set memory depth", written "ACQuire:POINts{0}", gets ":MODE MANual;:ACQuire:POINts 100000" for a number
    //     and ":MODE AUTO" for "AUTO" (Write).
    //   - CHANNEL 1'S OFFSET, its width trigger and its trigger's channel ("C1") as the RTA4000's (RohdeSchwarz); 10 divisions across
    //     and 10 down; no frequency counter.
    //
    // Not set by CRT, and to be right on the scope: "ACQuire:COUNt" 1 (one acquisition a "SINGle"), the acquisition type "SAMPle"
    // (a peak-detect record has two values a point, which CRT does not read), and the time reference in the middle (50 %).
    // ###########################################################################################
    public sealed class RohdeSchwarzMxoFamily : WaveformFamily
    {
        public static readonly RohdeSchwarzMxoFamily Instance = new();

        public const string FamilyName = "Rohde & Schwarz MXO";

        // The record's length while the live screen is read: a screen's worth of points - 1,000 a division.
        public const int ScreenPoints = 10_000;

        // The codes a division its volts are turned into, round the middle of the screen at MiddleCode: 250 codes over its 10 divisions.
        public const double CodesADivision = 25;
        public const double MiddleCode = 128;

        // The operation status register's condition bits (the manual's Table 17-3).
        private const int MeasuringBit = 16;
        private const int WaitingForTriggerBit = 32;
        private const int TriggeredBit = 64;

        // The volts' scale each connection's points were last given - what PointsAsync turns volts into codes by.
        private static readonly ConditionalWeakTable<IScopeClient, VoltsScale> Scales = new();

        private RohdeSchwarzMxoFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Rohde & Schwarz's MXO series";

        public override int BytesPerPoint => 4;

        public override bool ScreenIsTheRecord => true;

        // Rigol's, less what this scope has no command for: the waveform reader's channel, and a read range.
        public override IReadOnlyList<ScopeCommand> Required { get; } =
        [
            .. DeepCaptureCommands.Required.Except(
            [
                ScopeCommand.QueryWaveformSource, ScopeCommand.SetWaveformSource, ScopeCommand.WaveformFromChannel1,
                ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart, ScopeCommand.QueryWaveformStop, ScopeCommand.SetWaveformStop,
            ]),
        ];

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",
            [ScopeCommand.DrainErrorQueue] = "SYSTem:ERRor?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = "MEASurement1:STATistics:RESet",
            [ScopeCommand.QueryActiveTrigger] = "STATus:OPERation:CONDition?;:TRIGger:MODE?",
            [ScopeCommand.Stop] = "STOP",
            [ScopeCommand.Single] = "SINGle",
            [ScopeCommand.ForceTrigger] = "TRIGger:FORCe",
            [ScopeCommand.Run] = "RUN",
            [ScopeCommand.QueryTriggerMode] = "TRIGger:EVENt1:TYPE?",
            [ScopeCommand.QueryTriggerLevel] = "TRIGger:EVENt1:LEVel1?",
            [ScopeCommand.SetTriggerLevel] = "TRIGger:EVENt1:LEVel1 {0}",
            [ScopeCommand.QueryTriggerEdge] = "TRIGger:EVENt1:EDGE:SLOPe?",
            [ScopeCommand.TriggerRisingEdge] = "TRIGger:EVENt1:TYPE EDGE;:TRIGger:EVENt1:EDGE:SLOPe POSitive",
            [ScopeCommand.TriggerFallingEdge] = "TRIGger:EVENt1:TYPE EDGE;:TRIGger:EVENt1:EDGE:SLOPe NEGative",
            [ScopeCommand.QueryPulseTrigger] = "TRIGger:EVENt1:WIDTh:POLarity?;:TRIGger:EVENt1:WIDTh:RANGe?",
            [ScopeCommand.QueryPulseWidthLonger] = "TRIGger:EVENt1:WIDTh:WIDTh?",
            [ScopeCommand.QueryPulseWidthShorter] = "TRIGger:EVENt1:WIDTh:WIDTh?",
            [ScopeCommand.TriggerHighPulseLonger] =
                "TRIGger:EVENt1:TYPE WIDTh;:TRIGger:EVENt1:WIDTh:POLarity POSitive;:TRIGger:EVENt1:WIDTh:RANGe LONGer;:TRIGger:EVENt1:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerHighPulseShorter] =
                "TRIGger:EVENt1:TYPE WIDTh;:TRIGger:EVENt1:WIDTh:POLarity POSitive;:TRIGger:EVENt1:WIDTh:RANGe SHORter;:TRIGger:EVENt1:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerLowPulseLonger] =
                "TRIGger:EVENt1:TYPE WIDTh;:TRIGger:EVENt1:WIDTh:POLarity NEGative;:TRIGger:EVENt1:WIDTh:RANGe LONGer;:TRIGger:EVENt1:WIDTh:WIDTh {0}",
            [ScopeCommand.TriggerLowPulseShorter] =
                "TRIGger:EVENt1:TYPE WIDTh;:TRIGger:EVENt1:WIDTh:POLarity NEGative;:TRIGger:EVENt1:WIDTh:RANGe SHORter;:TRIGger:EVENt1:WIDTh:WIDTh {0}",
            [ScopeCommand.QueryPulseTriggerLevel] = "TRIGger:EVENt1:LEVel1?",
            [ScopeCommand.SetPulseTriggerLevel] = "TRIGger:EVENt1:LEVel1 {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = "TRIGger:EVENt1:SOURce?",
            [ScopeCommand.EdgeTriggerOnChannel1] = "TRIGger:EVENt1:SOURce C1",
            [ScopeCommand.QueryPulseTriggerSource] = "TRIGger:EVENt1:SOURce?",
            [ScopeCommand.PulseTriggerOnChannel1] = "TRIGger:EVENt1:SOURce C1",
            [ScopeCommand.QueryTimeDiv] = "TIMebase:SCALe?",
            [ScopeCommand.SetTimeDiv] = "TIMebase:SCALe {0}",
            [ScopeCommand.QueryVoltsDiv] = "CHANnel1:SCALe?",
            [ScopeCommand.SetVoltsDiv] = "CHANnel1:SCALe {0}",

            // Its display is not drawn while it is controlled over the network, until it is told to be.
            [ScopeCommand.DumpImage] = "SYSTem:DISPlay:UPDate ON;:HCOPy:DATA?",
            [ScopeCommand.QueryMemoryDepth] = "ACQuire:POINts:MODE?;:ACQuire:POINts?",
            [ScopeCommand.SetMemoryDepth] = "ACQuire:POINts{0}",
            [ScopeCommand.QuerySampleRate] = "ACQuire:SRATe?",
            [ScopeCommand.QueryTriggerSweep] = "TRIGger:MODE?",
            [ScopeCommand.SetTriggerSweep] = "TRIGger:MODE {0}",
            [ScopeCommand.QueryTimeOffset] = "TIMebase:HORizontal:POSition?",
            [ScopeCommand.QueryChannelShown] = "CHANnel1:STATe?",
            [ScopeCommand.QueryChannelOffset] = "CHANnel1:OFFSet?;:CHANnel1:POSition?;:CHANnel1:SCALe?",
            [ScopeCommand.SetChannelOffset] = "CHANnel1:POSition 0;:CHANnel1:OFFSet {0}",
            [ScopeCommand.QueryChannelCoupling] = "CHANnel1:COUPling?",
            [ScopeCommand.QueryWaveformMode] = "EXPort:WAVeform:SCOPe?",
            [ScopeCommand.SetWaveformMode] = "EXPort:WAVeform:SCOPe {0}",
            [ScopeCommand.WaveformFromScreen] = "EXPort:WAVeform:SCOPe DISPlay",
            [ScopeCommand.WaveformFromMemory] = "EXPort:WAVeform:SCOPe ALL",
            [ScopeCommand.QueryWaveformFormat] = "FORMat:DATA?",
            [ScopeCommand.SetWaveformFormat] = "FORMat:DATA {0}",
            [ScopeCommand.WaveformAsBytes] = "FORMat:DATA REAL,32;:FORMat:BORDer LSBFirst",
            [ScopeCommand.QueryWaveformPreamble] = "CHANnel1:DATA:HEADer?",
            [ScopeCommand.QueryWaveformData] = "CHANnel1:DATA:VALues?",
        };

        public override string Read(ScopeCommand query, string answer)
        {
            string text = (answer ?? string.Empty).Trim();
            string[] parts = [.. text.Split(';').Select(part => part.Trim())];

            return query switch
            {
                ScopeCommand.QueryActiveTrigger => RohdeSchwarzMxoFamily.StatusOf(parts) ?? text,
                ScopeCommand.QueryTriggerMode => RohdeSchwarz.TriggerTypeOf(text),
                ScopeCommand.QueryPulseTrigger => RohdeSchwarz.PulseOf(parts) ?? text,
                ScopeCommand.QueryEdgeTriggerSource or ScopeCommand.QueryPulseTriggerSource => RohdeSchwarz.ChannelOf(text),
                ScopeCommand.QueryMemoryDepth => RohdeSchwarz.DepthOf(parts) ?? text,
                ScopeCommand.QueryChannelOffset => RohdeSchwarz.OffsetOf(parts) ?? text,
                ScopeCommand.QueryChannelCoupling => RohdeSchwarz.CouplingOf(text),
                _ => text,
            };
        }

        public override string Write(ScopeCommand set, string value) => set switch
        {
            ScopeCommand.SetChannelOffset => ScopeAnswers.Negated(value),
            ScopeCommand.SetMemoryDepth => ScopeAnswers.Is(value, RohdeSchwarz.Automatic) ? ":MODE AUTO" : ":MODE MANual;:ACQuire:POINts " + value.Trim(),
            _ => value,
        };

        // ###########################################################################################
        // The trigger's status as Rigol says it, from the operation register's condition and the trigger mode - null where the first
        // is no number. The waiting and triggered bits stay set once an acquisition has ended (96): only "measuring" says it runs.
        // ###########################################################################################
        internal static string? StatusOf(IReadOnlyList<string> parts)
        {
            if (parts.Count == 0 || !ScopeAnswers.TryNumber(parts[0], prefixedByItself: false, out double number))
            {
                return null;
            }

            int condition = (int)number;

            if ((condition & MeasuringBit) == 0)
            {
                return ScopeAnswers.Stopped;
            }

            if ((condition & TriggeredBit) != 0)
            {
                return ScopeAnswers.Triggered;
            }

            if ((condition & WaitingForTriggerBit) == 0)
            {
                return ScopeAnswers.Running;
            }

            bool onItsOwn = parts.Count > 1 && (ScopeAnswers.Is(parts[1], "AUTO") || parts[1].StartsWith("FRE", StringComparison.OrdinalIgnoreCase));
            return onItsOwn ? ScopeAnswers.OnItsOwn : ScopeAnswers.Waiting;
        }

        // ###########################################################################################
        // THE SCALE: the header, then the volts a division and channel 1's offset by the model's own readings - Rigol's ten numbers,
        // its volts' half the one PointsAsync turns this connection's volts into codes by from now on. The header as the scope said it
        // - no scale - where any of it cannot be read, or it holds two values a point.
        // ###########################################################################################
        public override async Task<string> AskAsync(IScopeClient scope, ScopeCommands commands, ScopeCommand query, CancellationToken cancellationToken)
        {
            string answer = await base.AskAsync(scope, commands, query, cancellationToken).ConfigureAwait(false);

            if (query != ScopeCommand.QueryWaveformPreamble || answer.Length == 0)
            {
                return answer;
            }

            string voltsDiv = await base.AskAsync(scope, commands, ScopeCommand.QueryVoltsDiv, cancellationToken).ConfigureAwait(false);
            string offset = await base.AskAsync(scope, commands, ScopeCommand.QueryChannelOffset, cancellationToken).ConfigureAwait(false);

            if (RohdeSchwarzMxoFamily.ScaleOf(answer, voltsDiv, offset) is not (string preamble, VoltsScale volts))
            {
                return answer;
            }

            Scales.AddOrUpdate(scope, volts);
            return preamble;
        }

        // The header "first time,last time,points,values a point", the volts a division and the offset as CRT reads it (how far 0 V
        // stands from the middle) as Rigol's ten numbers, and the volts' scale they hold - null for anything else.
        internal static (string Preamble, VoltsScale Volts)? ScaleOf(string header, string voltsDivision, string offset)
        {
            string[] parts = header.Split(',');
            var numbers = new double[4];

            if (parts.Length != 4)
            {
                return null;
            }

            for (int i = 0; i < numbers.Length; i++)
            {
                if (!double.TryParse(parts[i].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[i]) || !double.IsFinite(numbers[i]))
                {
                    return null;
                }
            }

            (double first, double last, double points, double valuesAPoint) = (numbers[0], numbers[1], numbers[2], numbers[3]);

            if (points < 0 || points > int.MaxValue || valuesAPoint != 1
                || !double.TryParse(voltsDivision, NumberStyles.Float, CultureInfo.InvariantCulture, out double perDivision) || !(perDivision > 0)
                || !double.TryParse(offset, NumberStyles.Float, CultureInfo.InvariantCulture, out double zeroFromMiddle) || !double.IsFinite(zeroFromMiddle))
            {
                return null;
            }

            // Sample 0 at the first time and the last sample at the last: so many steps between them, one fewer than points.
            double step = points > 1 && last > first ? (last - first) / (points - 1) : 1e-9;
            var volts = new VoltsScale(perDivision / CodesADivision, -zeroFromMiddle);

            return (ScopeAnswers.Preamble((long)points, step, first, 0, volts.VoltsACode, -volts.MiddleVolts / volts.VoltsACode, MiddleCode), volts);
        }

        // ###########################################################################################
        // The points as volts - four bytes each, least significant first - turned into codes by the scale last asked on this
        // connection (asked first where none was); a part of the memory by the points to skip and how many, after the question.
        // ###########################################################################################
        public override async Task<byte[]?> PointsAsync(
            IScopeClient scope, ScopeCommands commands, (long First, long Count)? range, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (!Scales.TryGetValue(scope, out VoltsScale? scale))
            {
                await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformPreamble, cancellationToken).ConfigureAwait(false);

                if (!Scales.TryGetValue(scope, out scale))
                {
                    return null;
                }
            }

            string question = commands[ScopeCommand.QueryWaveformData];

            if (range is (long first, long count))
            {
                question += " " + (first - 1).ToString(CultureInfo.InvariantCulture) + "," + count.ToString(CultureInfo.InvariantCulture);
            }

            byte[] raw = await scope.QueryBinaryBlockAsync(question, cancellationToken).ConfigureAwait(false);

            return ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] payload) && payload.Length % 4 == 0
                ? RohdeSchwarzMxoFamily.CodesOf(payload, scale)
                : null;
        }

        // Volts - 32-bit floating point numbers, least significant byte first - as codes of `scale`, cut off at 0 and 255.
        internal static byte[] CodesOf(ReadOnlySpan<byte> volts, VoltsScale scale)
        {
            var codes = new byte[volts.Length / 4];

            for (int i = 0; i < codes.Length; i++)
            {
                double value = BinaryPrimitives.ReadSingleLittleEndian(volts.Slice(i * 4, 4));
                double code = Math.Round(((value - scale.MiddleVolts) / scale.VoltsACode) + MiddleCode);

                codes[i] = double.IsNaN(code) ? (byte)MiddleCode : (byte)Math.Clamp(code, 0, 255);
            }

            return codes;
        }

        // ###########################################################################################
        // The waveform reader set as Rigol's is - and THE RECORD KEPT AT ScreenPoints, by the model's "Set memory depth", as the
        // record is all the screen's points there are; the depth found is the last thing put back.
        // ###########################################################################################
        public override async Task<IReadOnlyList<ScopeSetting>> PrepareScreenAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(commands);

            string depth = await this.AskAsync(scope, commands, ScopeCommand.QueryMemoryDepth, cancellationToken).ConfigureAwait(false);
            IReadOnlyList<ScopeSetting> back = await base.PrepareScreenAsync(scope, commands, cancellationToken).ConfigureAwait(false);

            if (depth.Length == 0 || !commands.Has(ScopeCommand.SetMemoryDepth))
            {
                return back;
            }

            await WaveformFamily.SendAllAsync(
                scope, commands.Fill(ScopeCommand.SetMemoryDepth, ScreenPoints.ToString(CultureInfo.InvariantCulture)), cancellationToken).ConfigureAwait(false);

            return [.. back, commands.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, depth)];
        }

        // The volts a code is worth, and the volts in the middle of the screen (at MiddleCode).
        internal sealed record VoltsScale(double VoltsACode, double MiddleVolts);
    }
}
