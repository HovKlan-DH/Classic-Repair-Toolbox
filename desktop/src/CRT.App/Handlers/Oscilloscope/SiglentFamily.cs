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
    // SIGLENT'S SERIES WITH THE NEWER COMMAND SET - SDS800X HD, SDS1000X HD, SDS2000X HD, SDS2000X Plus, SDS3000X HD, SDS5000X, SDS6000
    // Pro, SDS6000A, SDS6000L, SDS7000A, SHS800X and SHS1000X - read as the "SDS Series Digital Oscilloscope Programming Guide" says
    // (EN11H, one guide for them all). NOT TRIED ON A SCOPE: written from the guide and held to a simulated one (the tests'
    // SimulatedSiglent) - "Test deep capture" on a person's own scope is its proof.
    //
    // What differs from Rigol's, and how it is read:
    //
    //   - ITS SCALE IS A BLOCK OF BYTES, not a line: ":WAVeform:PREamble?" answers the 346 bytes of a descriptor (SiglentDescriptor) -
    //     how many points, the time between two, the volts a division, the offset, the codes a division and the probe's factor -
    //     which is turned into Rigol's ten numbers here (AskAsync). The record lies across the screen, its middle the trigger delay
    //     from the trigger: its first point is at delay - half the record's time.
    //   - ITS POINTS ARE SIGNED BYTES, the middle of the screen at 0: 128 is added to each, and the scale's middle put at 128.
    //   - A MODEL OF MORE THAN 8 BITS SENDS TWO BYTES A POINT: "when the vertical resolution is set to 10 bit or the ADC bit is more than
    //     8bit, it must to use the command to set to WORD before transferring waveform data" (EN11H p1031) - so its "Waveform as bytes"
    //     is ":WAVeform:WIDTh WORD", which is what an empty value is filled with too: a model of 8 bits sends the same bytes at the
    //     word's top (a community driver reads every series so). The converter's bits stand at the word's top and those under them are
    //     zero (p1037). Which of the two widths it sends is the scope's to say - the descriptor's COMM_TYPE - and so is which byte
    //     comes first (COMM_ORDER; ":WAVeform:BYTeorder" may have been set to MSB by another program): never the model's value alone
    //     (PointsAsync). A read speed counts such a point as one byte (BytesPerPoint), measured and used alike.
    //   - A BLOCK OF WORDS MAY ANNOUNCE ITS POINTS AND NOT ITS BYTES: measured by a community driver on the SDS7000A, on the SDS2000X HD with
    //     firmware 1.2.0 to 1.2.2 and on the SDS2000X Plus up to 1.3.9R6 - the guide's own words are "the number of the waveform data
    //     points" (p1036). Told by the number of points asked for (PointsToCome.BytesOf), never by the model or its firmware.
    //   - THE CODES A DIVISION DIFFER BY MODEL AND BY THE VOLTS A DIVISION (30 on most, fewer on the SDS6000 family), so they are the
    //     descriptor's every time - for a model of 10 or 12 bits the descriptor's number is of the wider code, and is divided by what
    //     that code is wider than a byte (CodesADivision). Words with fewer than 25 of a byte's codes a division - the SDS6000
    //     family's 4 to 10.6 - are read at 25, as they hold the steps between (CodesTakenADivision).
    //   - THERE ARE NO "SCREEN'S POINTS": ":WAVeform:DATA?" reads the acquisition's record, thinned by ":WAVeform:INTerval". So the
    //     model's "waveform mode" IS that interval: the memory is read with 1, and before the screen's scale is asked the record's
    //     length is asked and the interval set so that at most ScreenPointsAtMost points come (BeforeScreenScaleAsync). Thinned points
    //     are every n-th sample - a spike between two of them is not seen on CRT's live screen, as it is on Rigol's.
    //   - A PART OF THE MEMORY is read by its first point, 0 the first, and HOW MANY (":WAVeform:STARt", ":WAVeform:POINt") - the
    //     model's "read range" - where Rigol's is its first and its last point (RangeOf). They stay as another program left them, so both
    //     the screen and the memory are read from 0 and with 0 points, which is all of them (the guide's own programs send it so).
    //   - THE MEMORY DEPTH IS A WORD ("10k", "1.25M", "200M") and only the most the scope takes: the record is as long as the screen
    //     at the sample rate, never longer than the depth. Read as a number of points, written as the word (Siglent.DepthWord).
    //   - THE TRIGGER'S STATUS is one of Arm, Ready, Auto, Trig'd, Stop, Roll (Siglent.StatusOf); a single acquisition is the sweep
    //     ":TRIGger:MODE SINGle", a forced one ":TRIGger:MODE FTRIG" - so the sweep found is read first and put back, and putting it
    //     back makes the scope run (SweepSetsRunning).
    //
    // What the guide does not settle, for whoever tries it on a scope:
    //   - THE SIGN OF THE TRIGGER DELAY in the descriptor: the guide's revisions say it both ways (E11A to EN11C "-delay", EN11F to
    //     EN11H "+delay"). The newest is taken (DelaySign). With the trigger in the middle of the screen it does not matter.
    //   - Whether ":TRIGger:RUN" after a single acquisition runs on or for one trigger more: the guide has only "sets the oscilloscope to
    //     run" (p733), and a single acquisition IS a trigger mode here. So "Run" is ":TRIGger:MODE AUTO" - "begins to search for the
    //     trigger signal" (p732) - which leaves the single mode whatever RUN does.
    //   - Whether the record can be read while the scope runs, as the live screen does; whether ":TRIGger:MODE FTRIG" (firmware of
    //     2023 and later) ends an armed single acquisition; and that the depth is set while it runs (a community driver's finding).
    //   - Two bytes a point on the models over 8 bits, as the guide has it: a community driver reads those models by bytes, faster.
    //   - Numbers come with three digits unless ":FORMat:DATA" is raised, which CRT does not do: no frequency counter is read.
    // ###########################################################################################
    public sealed class SiglentFamily : WaveformFamily
    {
        public static readonly SiglentFamily Instance = new();

        public const string FamilyName = "Siglent";

        // The most points the live screen is thinned to.
        public const int ScreenPointsAtMost = 1_400;

        // The trigger delay's sign in the descriptor, as the guide's newest revisions have it: time = delay - half the screen + ...
        internal const double DelaySign = 1;

        // What each connection's record was last thinned by for the screen: how many points it holds, and every which one is sent.
        private static readonly ConditionalWeakTable<IScopeClient, ThinnedRecord> Thinned = new();

        // How each connection's points come, by its descriptor last asked.
        private static readonly ConditionalWeakTable<IScopeClient, PointsToCome> ToCome = new();

        private SiglentFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Siglent's series with the newer command set";

        // 30 on most models; on the SDS6000 family down to 4 a division read a byte a point.
        public override (double Least, double Most) CodesPerDivision => (3.5, 32.5);

        // A community driver leaves 50 ms between two commands on the SDS2000X Plus.
        public override TimeSpan StatusLookEvery => TimeSpan.FromMilliseconds(50);

        public override bool SweepSetsRunning => true;

        public override bool ScreenIsThinnedRecord => true;

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",

            // In none of Siglent's guides - what every published Siglent model has, and has had since CRT 3.
            [ScopeCommand.DrainErrorQueue] = ":SYST:ERR?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = ":MEASure:ADVanced:STATistics:RESet",
            [ScopeCommand.QueryActiveTrigger] = ":TRIGger:STATus?",
            [ScopeCommand.Stop] = ":TRIGger:STOP",
            [ScopeCommand.Single] = ":TRIGger:MODE SINGle",
            [ScopeCommand.ForceTrigger] = ":TRIGger:MODE FTRIG",
            [ScopeCommand.Run] = ":TRIGger:MODE AUTO",
            [ScopeCommand.QueryTriggerMode] = ":TRIGger:TYPE?",
            [ScopeCommand.QueryTriggerLevel] = ":TRIGger:EDGE:LEVel?",
            [ScopeCommand.SetTriggerLevel] = ":TRIGger:EDGE:LEVel {0}",
            [ScopeCommand.QueryTriggerEdge] = ":TRIGger:EDGE:SLOPe?",
            [ScopeCommand.TriggerRisingEdge] = ":TRIGger:TYPE EDGE;:TRIGger:EDGE:SLOPe RISing",
            [ScopeCommand.TriggerFallingEdge] = ":TRIGger:TYPE EDGE;:TRIGger:EDGE:SLOPe FALLing",
            [ScopeCommand.QueryPulseTrigger] = ":TRIGger:PULSe:POLarity?;:TRIGger:PULSe:LIMit?",
            [ScopeCommand.QueryPulseWidthLonger] = ":TRIGger:PULSe:TLOWer?",
            [ScopeCommand.QueryPulseWidthShorter] = ":TRIGger:PULSe:TUPPer?",

            // The limit before the width: the other width's command "is not valid" in a limit's kind.
            [ScopeCommand.TriggerHighPulseLonger] =
                ":TRIGger:TYPE PULSE;:TRIGger:PULSe:POLarity POSitive;:TRIGger:PULSe:LIMit GREATerthan;:TRIGger:PULSe:TLOWer {0}",
            [ScopeCommand.TriggerHighPulseShorter] =
                ":TRIGger:TYPE PULSE;:TRIGger:PULSe:POLarity POSitive;:TRIGger:PULSe:LIMit LESSthan;:TRIGger:PULSe:TUPPer {0}",
            [ScopeCommand.TriggerLowPulseLonger] =
                ":TRIGger:TYPE PULSE;:TRIGger:PULSe:POLarity NEGative;:TRIGger:PULSe:LIMit GREATerthan;:TRIGger:PULSe:TLOWer {0}",
            [ScopeCommand.TriggerLowPulseShorter] =
                ":TRIGger:TYPE PULSE;:TRIGger:PULSe:POLarity NEGative;:TRIGger:PULSe:LIMit LESSthan;:TRIGger:PULSe:TUPPer {0}",
            [ScopeCommand.QueryPulseTriggerLevel] = ":TRIGger:PULSe:LEVel?",
            [ScopeCommand.SetPulseTriggerLevel] = ":TRIGger:PULSe:LEVel {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = ":TRIGger:EDGE:SOURce?",
            [ScopeCommand.EdgeTriggerOnChannel1] = ":TRIGger:EDGE:SOURce C1",
            [ScopeCommand.QueryPulseTriggerSource] = ":TRIGger:PULSe:SOURce?",
            [ScopeCommand.PulseTriggerOnChannel1] = ":TRIGger:PULSe:SOURce C1",
            [ScopeCommand.QueryTimeDiv] = ":TIMebase:SCALe?",
            [ScopeCommand.SetTimeDiv] = ":TIMebase:SCALe {0}",
            [ScopeCommand.QueryVoltsDiv] = ":CHANnel1:SCALe?",
            [ScopeCommand.SetVoltsDiv] = ":CHANnel1:SCALe {0}",
            [ScopeCommand.DumpImage] = ":PRINt? PNG",
            [ScopeCommand.QueryMemoryDepth] = ":ACQuire:MDEPth?",
            [ScopeCommand.SetMemoryDepth] = ":ACQuire:MDEPth {0}",
            [ScopeCommand.QuerySampleRate] = ":ACQuire:SRATe?",
            [ScopeCommand.QueryTriggerSweep] = ":TRIGger:MODE?",
            [ScopeCommand.SetTriggerSweep] = ":TRIGger:MODE {0}",
            [ScopeCommand.QueryTimeOffset] = ":TIMebase:DELay?",
            [ScopeCommand.QueryChannelShown] = ":CHANnel1:SWITch?",
            [ScopeCommand.QueryChannelOffset] = ":CHANnel1:OFFSet?",
            [ScopeCommand.SetChannelOffset] = ":CHANnel1:OFFSet {0}",
            [ScopeCommand.QueryChannelCoupling] = ":CHANnel1:COUPling?",
            [ScopeCommand.QueryWaveformSource] = ":WAVeform:SOURce?",
            [ScopeCommand.SetWaveformSource] = ":WAVeform:SOURce {0}",
            [ScopeCommand.WaveformFromChannel1] = ":WAVeform:SOURce C1",

            // Its "mode" is how the record is thinned: every point for the memory, and for the screen an interval worked out from
            // the record's length (BeforeScreenScaleAsync) - both from the record's first point and to its last.
            [ScopeCommand.QueryWaveformMode] = ":WAVeform:INTerval?",
            [ScopeCommand.SetWaveformMode] = ":WAVeform:INTerval {0}",
            [ScopeCommand.WaveformFromScreen] = ":WAVeform:STARt 0;:WAVeform:POINt 0",
            [ScopeCommand.WaveformFromMemory] = ":WAVeform:STARt 0;:WAVeform:POINt 0;:WAVeform:INTerval 1",
            [ScopeCommand.QueryWaveformFormat] = ":WAVeform:WIDTh?",
            [ScopeCommand.SetWaveformFormat] = ":WAVeform:WIDTh {0}",
            [ScopeCommand.WaveformAsBytes] = ":WAVeform:WIDTh WORD",

            // Its read range: the first point, 0 the first, and how many (RangeOf).
            [ScopeCommand.QueryWaveformStart] = ":WAVeform:STARt?",
            [ScopeCommand.SetWaveformStart] = ":WAVeform:STARt {0}",
            [ScopeCommand.QueryWaveformStop] = ":WAVeform:POINt?",
            [ScopeCommand.SetWaveformStop] = ":WAVeform:POINt {0}",
            [ScopeCommand.QueryWaveformPreamble] = ":WAVeform:PREamble?",
            [ScopeCommand.QueryWaveformData] = ":WAVeform:DATA?",
        };

        public override string Read(ScopeCommand query, string answer)
        {
            string text = (answer ?? string.Empty).Trim();
            string[] parts = [.. text.Split(';').Select(part => part.Trim())];

            return query switch
            {
                ScopeCommand.QueryActiveTrigger => Siglent.StatusOf(text),
                ScopeCommand.QueryTriggerMode => SiglentFamily.TriggerTypeOf(text),
                ScopeCommand.QueryTriggerEdge => SiglentFamily.EdgeOf(text),
                ScopeCommand.QueryPulseTrigger => SiglentFamily.PulseOf(parts) ?? text,
                ScopeCommand.QueryEdgeTriggerSource or ScopeCommand.QueryPulseTriggerSource => Siglent.ChannelOf(text),
                ScopeCommand.QueryMemoryDepth => ScopeAnswers.Number(text, prefixedByItself: true),
                ScopeCommand.QueryChannelShown => Siglent.ShownOf(text),
                ScopeCommand.QueryTriggerLevel or ScopeCommand.QueryPulseTriggerLevel or ScopeCommand.QueryPulseWidthLonger
                    or ScopeCommand.QueryPulseWidthShorter or ScopeCommand.QueryTimeDiv or ScopeCommand.QueryVoltsDiv or ScopeCommand.QuerySampleRate
                    or ScopeCommand.QueryTimeOffset or ScopeCommand.QueryChannelOffset => ScopeAnswers.Number(text),
                _ => text,
            };
        }

        public override string Write(ScopeCommand set, string value) =>
            set == ScopeCommand.SetMemoryDepth ? Siglent.DepthWord(value, "k") : value;

        // "EDGE" and "PULSE" as Rigol's - any other kind as the scope says it.
        internal static string TriggerTypeOf(string answer) =>
            ScopeAnswers.Is(answer, "EDGE") ? ScopeAnswers.Edge
            : ScopeAnswers.Is(answer, "PULSE", "PULS") ? ScopeAnswers.Pulse
            : answer;

        // "RISing" and "FALLing" as Rigol's - "ALTernate" as the scope says it.
        internal static string EdgeOf(string answer) =>
            answer.StartsWith("RIS", StringComparison.OrdinalIgnoreCase) ? ScopeAnswers.Rising
            : answer.StartsWith("FALL", StringComparison.OrdinalIgnoreCase) ? ScopeAnswers.Falling
            : answer;

        // The polarity and the limit's kind as a pulse of Rigol's - null for one between two widths, or outside them.
        internal static string? PulseOf(IReadOnlyList<string> parts)
        {
            if (parts.Count != 2)
            {
                return null;
            }

            bool? high = parts[0].StartsWith("POS", StringComparison.OrdinalIgnoreCase) ? true
                : parts[0].StartsWith("NEG", StringComparison.OrdinalIgnoreCase) ? false
                : null;
            bool? longer = parts[1].StartsWith("GREAT", StringComparison.OrdinalIgnoreCase) ? true
                : parts[1].StartsWith("LESS", StringComparison.OrdinalIgnoreCase) ? false
                : null;

            return high is bool isHigh && longer is bool isLonger ? ScopeAnswers.PulseOf(isHigh, isLonger) : null;
        }

        // ###########################################################################################
        // THE SCALE: the descriptor's bytes as Rigol's ten numbers - nothing where no descriptor came back. Thinned for the screen
        // (the descriptor's own "data interval"), its points are every n-th of the record.
        // ###########################################################################################
        public override async Task<string> AskAsync(IScopeClient scope, ScopeCommands commands, ScopeCommand query, CancellationToken cancellationToken)
        {
            if (query != ScopeCommand.QueryWaveformPreamble)
            {
                return await base.AskAsync(scope, commands, query, cancellationToken).ConfigureAwait(false);
            }

            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (await SiglentFamily.DescriptorAsync(scope, commands, cancellationToken).ConfigureAwait(false) is not { } descriptor)
            {
                return string.Empty;
            }

            Thinned.TryGetValue(scope, out ThinnedRecord? thinned);
            return SiglentFamily.PreambleOf(descriptor, thinned) ?? string.Empty;
        }

        private static async Task<SiglentDescriptor?> DescriptorAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            string question = commands[ScopeCommand.QueryWaveformPreamble];

            if (question.Length == 0)
            {
                return null;
            }

            byte[] raw = await scope.QueryBinaryBlockAsync(question, cancellationToken).ConfigureAwait(false);
            SiglentDescriptor? descriptor = ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] payload) ? SiglentDescriptor.TryRead(payload) : null;

            if (descriptor is not null)
            {
                Thinned.TryGetValue(scope, out ThinnedRecord? thinned);
                ToCome.GetOrCreateValue(scope).Follow(descriptor, SiglentFamily.PointsOf(descriptor, thinned).Sent);
            }

            return descriptor;
        }

        // ###########################################################################################
        // THE POINTS, A BYTE EACH, whether the scope sends one or two bytes a point - as its descriptor last said, which every reading of
        // the scale asks for after the width was set; asked for here on a connection where nobody has yet ("Try it" on the points
        // alone). Words are read in the order the descriptor names and to the codes a division its scale was said in. Null for a
        // block that is no whole number of points.
        // ###########################################################################################
        public override async Task<byte[]?> PointsAsync(
            IScopeClient scope, ScopeCommands commands, (long First, long Count)? range, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (!ToCome.TryGetValue(scope, out PointsToCome? points))
            {
                await SiglentFamily.DescriptorAsync(scope, commands, cancellationToken).ConfigureAwait(false);
                ToCome.TryGetValue(scope, out points);
            }

            string question = commands[ScopeCommand.QueryWaveformData];

            if (points is not { InWords: true })
            {
                byte[] bytes = await scope.QueryBinaryBlockAsync(question, cancellationToken).ConfigureAwait(false);
                return ScopePayloadParser.TryExtractBinaryPayload(bytes, out byte[] signed) ? Siglent.Unsigned(signed) : null;
            }

            long wanted = range?.Count ?? points.Sent;
            byte[] raw = await scope.QueryBinaryBlockAsync(question, announced => points.BytesOf(announced, wanted), cancellationToken).ConfigureAwait(false);

            return ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] words)
                ? Siglent.UnsignedOfWords(words, points.HighByteFirst, points.Finer)
                : null;
        }

        // ###########################################################################################
        // HOW A CONNECTION'S POINTS COME, by its descriptor last asked: how many, a byte or a word each, a word's high byte first or last,
        // and how much finer than the word's top byte it is read (CodesTakenADivision) - the same as the scale said with it.
        // ###########################################################################################
        internal sealed class PointsToCome
        {
            // Whether the length its blocks of words announce counts their points - null until a block has told.
            private bool? thisAnnouncesPoints;

            public long Sent { get; private set; }

            public bool InWords { get; private set; }

            public bool HighByteFirst { get; private set; }

            public double Finer { get; private set; } = 1;

            public void Follow(SiglentDescriptor descriptor, long sent)
            {
                this.Sent = sent;
                this.InWords = descriptor.IsInWords;
                this.HighByteFirst = descriptor.HighByteFirst;
                this.Finer = SiglentFamily.CodesTakenADivision(descriptor) / SiglentFamily.CodesADivision(descriptor);
            }

            // ###########################################################################################
            // The bytes that follow a block of words announced as `announced` long, `wanted` points of it asked for. As many as twice the
            // points: it counts bytes, as a block should. As many as the points themselves, or an odd number: it counts points. Any
            // other length as the blocks before it had it, and as bytes where none has told.
            // ###########################################################################################
            public long BytesOf(int announced, long wanted)
            {
                if (wanted > 0 && announced == wanted * 2)
                {
                    this.thisAnnouncesPoints = false;
                }
                else if (announced % 2 != 0 || (this.thisAnnouncesPoints is null && wanted > 0 && announced == wanted))
                {
                    this.thisAnnouncesPoints = true;
                }

                return this.thisAnnouncesPoints == true ? announced * 2L : announced;
            }
        }

        // ###########################################################################################
        // A descriptor as Rigol's ten numbers - null where it holds no scale. `thinned` what the record was last thinned by for the
        // screen: the descriptor names the interval the points are sent at, but not whether its count is of the record or of what
        // is sent - so a count that is the record's own, at the interval the screen was set to, is divided by it, and any other is
        // taken as the points sent - of the record the screen was thinned from, where it is as many as that record sends.
        // ###########################################################################################
        internal static string? PreambleOf(SiglentDescriptor descriptor, ThinnedRecord? thinned)
        {
            ArgumentNullException.ThrowIfNull(descriptor);

            double probe = descriptor.Probe > 0 && double.IsFinite(descriptor.Probe) ? descriptor.Probe : 1;
            double voltsACode = descriptor.VoltsPerDivision * probe / SiglentFamily.CodesTakenADivision(descriptor);

            if (!(voltsACode > 0) || !double.IsFinite(voltsACode) || !(descriptor.SampleInterval > 0) || !double.IsFinite(descriptor.SampleInterval)
                || !double.IsFinite(descriptor.Offset) || !double.IsFinite(descriptor.Delay) || descriptor.Points < 0)
            {
                return null;
            }

            long interval = Math.Max(1, descriptor.Interval);
            (long sent, long record) = SiglentFamily.PointsOf(descriptor, thinned);

            // The record lies across the screen, whose middle is the delay from the trigger.
            double first = (DelaySign * descriptor.Delay) - (record * descriptor.SampleInterval / 2) + (Math.Max(0, descriptor.First) * descriptor.SampleInterval);

            return ScopeAnswers.Preamble(
                sent, descriptor.SampleInterval * interval, first, 0, voltsACode, descriptor.Offset * probe / voltsACode, Siglent.MiddleCode);
        }

        // The points sent and the record they are of, as a descriptor counts them (PreambleOf).
        internal static (long Sent, long Record) PointsOf(SiglentDescriptor descriptor, ThinnedRecord? thinned)
        {
            ArgumentNullException.ThrowIfNull(descriptor);

            long interval = Math.Max(1, descriptor.Interval);
            long? screenRecord = thinned is { } screen && screen.Interval == interval ? screen.Points : null;
            bool countIsTheRecords = interval == 1 || screenRecord == descriptor.Points;
            long sent = countIsTheRecords ? (descriptor.Points + interval - 1) / interval : descriptor.Points;
            long record = countIsTheRecords ? descriptor.Points
                : screenRecord is long known && (known + interval - 1) / interval == sent ? known
                : sent * interval;

            return (sent, record);
        }

        // More codes a division than a byte has room for on a screen of 8 divisions.
        private const double MostOfAByte = 32;

        // ###########################################################################################
        // The codes a division of the byte at a point's top. The descriptor's own where a screen of 8 divisions fits a byte with it (30 on
        // most models). A larger number is of a wider code the byte is the top of - the converter's (its bits are the descriptor's
        // too: 120 of 10 bits is 30), one of 12 bits, or the word's 16 - and is divided by the first of those it fits a byte with
        // (480 and 7680 are 30, the SDS6000's 425 is 26.6). The first firmware wrote the largest and the smallest code where the codes a
        // division now stand - 127 and -128, or the same two of the wider code its words have - on models that have 30.
        // ###########################################################################################
        internal static double CodesADivision(SiglentDescriptor descriptor)
        {
            ArgumentNullException.ThrowIfNull(descriptor);

            double codes = descriptor.CodesPerDivision;
            bool areTheEnds = descriptor.AfterCodesPerDivision < 0 && codes == -descriptor.AfterCodesPerDivision - 1;

            if (!(codes > 0) || !double.IsFinite(codes) || areTheEnds)
            {
                return Siglent.UsualCodesADivision;
            }

            double[] wider = descriptor.AdcBits is > 8 and < 16 ? [1, Math.Pow(2, descriptor.AdcBits - 8), 16, 256] : [1, 16, 256];
            double ofAByte = wider.Order().Select(times => codes / times).FirstOrDefault(fits => fits <= MostOfAByte);

            return ofAByte > 0 ? ofAByte : Siglent.UsualCodesADivision;
        }

        // ###########################################################################################
        // The codes a division the points are read in: the byte's own - and from words no fewer than Rigol's 25, as a word holds the steps
        // between two of its top byte's (code review, 2026-12-23: an SDS6000A's 1 V a division came in steps of 94 mV, though the scope
        // had sent it 16 times finer). What lies past 5 divisions from the middle is then cut off, as on every other scope.
        // ###########################################################################################
        internal static double CodesTakenADivision(SiglentDescriptor descriptor)
        {
            double ofAByte = SiglentFamily.CodesADivision(descriptor);

            return descriptor.IsInWords ? Math.Max(ofAByte, DeepCaptureTest.RigolCodesPerDivision) : ofAByte;
        }

        // The first point, 0 the first, and how many.
        public override (string Start, string Stop) RangeOf(long first, long count) =>
            ((first - 1).ToString(CultureInfo.InvariantCulture), count.ToString(CultureInfo.InvariantCulture));

        // ###########################################################################################
        // The waveform reader set as Rigol's is - all of the record's points, a byte a point - and its read range put back too, which
        // Rigol's screen mode does not touch.
        // ###########################################################################################
        public override async Task<IReadOnlyList<ScopeSetting>> PrepareScreenAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(commands);

            string start = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformStart, cancellationToken).ConfigureAwait(false);
            string points = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformStop, cancellationToken).ConfigureAwait(false);
            IReadOnlyList<ScopeSetting> back = await base.PrepareScreenAsync(scope, commands, cancellationToken).ConfigureAwait(false);
            ScopeSetting[] range =
            [
                commands.Setting(ScopeCommand.SetWaveformStart, ScopeCommand.QueryWaveformStart, start),
                commands.Setting(ScopeCommand.SetWaveformStop, ScopeCommand.QueryWaveformStop, points),
            ];

            return [.. range.Where(setting => setting.Value?.Length > 0), .. back];
        }

        // ###########################################################################################
        // BEFORE THE SCREEN'S SCALE IS ASKED: the record's length asked with nothing thinned, and the interval set so that at most
        // ScreenPointsAtMost points of it are sent - by the model's "Set waveform mode", which is that interval. The record follows
        // the time per division and the depth, so it is asked every time the settings are.
        // ###########################################################################################
        public override async Task BeforeScreenScaleAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (!commands.Has(ScopeCommand.SetWaveformMode))
            {
                return;
            }

            await WaveformFamily.SendAllAsync(scope, commands.Fill(ScopeCommand.SetWaveformMode, "1"), cancellationToken).ConfigureAwait(false);

            if (await SiglentFamily.DescriptorAsync(scope, commands, cancellationToken).ConfigureAwait(false) is not { } whole)
            {
                return;
            }

            long interval = Siglent.ThinnedBy(whole.Points, ScreenPointsAtMost);

            Thinned.AddOrUpdate(scope, new ThinnedRecord(whole.Points, interval));
            await WaveformFamily.SendAllAsync(
                scope, commands.Fill(ScopeCommand.SetWaveformMode, interval.ToString(CultureInfo.InvariantCulture)), cancellationToken).ConfigureAwait(false);
        }
    }

    // A record's points, and every which one of them is sent for the screen.
    internal sealed record ThinnedRecord(long Points, long Interval);

    // ###########################################################################################
    // THE 346 BYTES ":WAVeform:PREamble?" ANSWERS (the guide's "Explanation of the descriptor block", least significant byte first):
    // whether a point is a byte or a word of two (32, COMM_TYPE) and which of a word's bytes comes first (34, COMM_ORDER), the points in
    // the data (116), the first point sent (132) and the interval between two sent (136), the volts a division (156) and the offset
    // (160) without the probe's factor (328), the codes a division (164) and what follows them (168 - the smallest code, on the first
    // firmware), the converter's bits (172 - 0 on the first firmware), the time between two samples (176) and the trigger delay (180).
    // ###########################################################################################
    internal sealed record SiglentDescriptor(
        long Points,
        long First,
        long Interval,
        double VoltsPerDivision,
        double Offset,
        double CodesPerDivision,
        double AfterCodesPerDivision,
        double SampleInterval,
        double Delay,
        double Probe,
        bool IsInWords = false,
        bool HighByteFirst = false,
        int AdcBits = 8)
    {
        public const int Length = 346;

        // The descriptor in `block` - null for anything shorter, or not named "WAVEDESC".
        public static SiglentDescriptor? TryRead(ReadOnlySpan<byte> block)
        {
            if (block.Length < Length || !block[..8].SequenceEqual("WAVEDESC"u8))
            {
                return null;
            }

            return new SiglentDescriptor(
                BinaryPrimitives.ReadInt32LittleEndian(block[116..]),
                BinaryPrimitives.ReadInt32LittleEndian(block[132..]),
                BinaryPrimitives.ReadInt32LittleEndian(block[136..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[156..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[160..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[164..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[168..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[176..]),
                BinaryPrimitives.ReadDoubleLittleEndian(block[180..]),
                BinaryPrimitives.ReadSingleLittleEndian(block[328..]),
                BinaryPrimitives.ReadInt16LittleEndian(block[32..]) != 0,
                BinaryPrimitives.ReadInt16LittleEndian(block[34..]) != 0,
                BinaryPrimitives.ReadInt16LittleEndian(block[172..]));
        }
    }

    // ###########################################################################################
    // WHAT BOTH OF SIGLENT'S COMMAND SETS SHARE: the trigger's status in the screen's own words, a channel as "C1", a memory depth as
    // a word, and points as signed bytes with 0 in the middle of the screen.
    // ###########################################################################################
    internal static class Siglent
    {
        // Where the middle of the screen is put, once 128 is added to every signed byte.
        public const double MiddleCode = 128;

        // On the SDS5000X and SDS2000X Plus by their guide, and on the older series 25 - what is taken where a scope says none.
        public const double UsualCodesADivision = 30;

        // ###########################################################################################
        // The status as Rigol says it: "Trig'd" triggered, "Auto" running on its own, "Ready" and "Arm" waiting for the trigger,
        // "Stop" stopped (a community driver has seen "FStop" too), "Roll" and any other word running - the answer as it was where
        // it is empty.
        // ###########################################################################################
        public static string StatusOf(string answer)
        {
            string word = (answer ?? string.Empty).Trim();

            if (word.Length == 0)
            {
                return word;
            }

            if (word.StartsWith("Trig", StringComparison.OrdinalIgnoreCase))
            {
                return ScopeAnswers.Triggered;
            }

            return ScopeAnswers.Is(word, "Auto") ? ScopeAnswers.OnItsOwn
                : ScopeAnswers.Is(word, "Ready", "Arm") ? ScopeAnswers.Waiting
                : ScopeAnswers.Is(word, "Stop", "FStop") ? ScopeAnswers.Stopped
                : ScopeAnswers.Running;
        }

        // "C1" as Rigol's "CHAN1" - anything else as the scope says it.
        public static string ChannelOf(string answer)
        {
            string word = (answer ?? string.Empty).Trim();

            return word.Length == 2 && word[0] is 'C' or 'c' && char.IsAsciiDigit(word[1]) ? "CHAN" + word[1] : word;
        }

        // "ON" and "OFF" as Rigol's "1" and "0".
        public static string ShownOf(string answer) =>
            ScopeAnswers.Is(answer, "ON", "1") ? ScopeAnswers.Shown
            : ScopeAnswers.Is(answer, "OFF", "0") ? ScopeAnswers.Hidden
            : (answer ?? string.Empty).Trim();

        // ###########################################################################################
        // A number of points as the word Siglent's depths are set by: 100000 is "100k", 1250000 "1.25M", 14000 "14k" - with `kilo` as
        // the series writes a thousand ("k" the newer, "K" the older). The value as it was where it is no number.
        // ###########################################################################################
        public static string DepthWord(string value, string kilo)
        {
            string text = (value ?? string.Empty).Trim();

            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double points) || !(points >= 0) || !double.IsFinite(points))
            {
                return text;
            }

            static string Of(double number) => number.ToString("0.####", CultureInfo.InvariantCulture);

            return points >= 1e9 ? Of(points / 1e9) + "G"
                : points >= 1e6 ? Of(points / 1e6) + "M"
                : points >= 1e3 ? Of(points / 1e3) + kilo
                : Of(points);
        }

        // Every which point of `points` is sent so that at most `atMost` come - 1 for a record that short.
        public static long ThinnedBy(long points, int atMost) => Math.Max(1, (points + atMost - 1) / atMost);

        // Signed bytes as unsigned codes: 128 added to each.
        public static byte[] Unsigned(byte[] signed)
        {
            ArgumentNullException.ThrowIfNull(signed);

            var codes = new byte[signed.Length];

            for (int i = 0; i < signed.Length; i++)
            {
                codes[i] = (byte)(signed[i] ^ 0x80);
            }

            return codes;
        }

        // ###########################################################################################
        // Signed words of two bytes, the low one first or - `highByteFirst` - the high one, as unsigned codes of one: each the nearest
        // byte of `finer` times the word's top byte - 1 for that byte itself - and 128 added. Its ends stay the ends, and what is past
        // a byte's is at them. Null for an odd number of bytes, which is no whole number of points.
        // ###########################################################################################
        public static byte[]? UnsignedOfWords(byte[] words, bool highByteFirst = false, double finer = 1)
        {
            ArgumentNullException.ThrowIfNull(words);

            if (words.Length % 2 != 0)
            {
                return null;
            }

            var codes = new byte[words.Length / 2];

            for (int i = 0; i < codes.Length; i++)
            {
                ReadOnlySpan<byte> word = words.AsSpan(i * 2, 2);
                int value = highByteFirst ? BinaryPrimitives.ReadInt16BigEndian(word) : BinaryPrimitives.ReadInt16LittleEndian(word);
                codes[i] = (byte)(Math.Clamp(Math.Floor((value * finer / 256) + 0.5), sbyte.MinValue, sbyte.MaxValue) + 128);
            }

            return codes;
        }
    }
}
