using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // SIGLENT'S OLDER SERIES - SDS1000X, SDS1000X+, SDS1000X-E (the SDS1202X-E among them), SDS2000X, and the SDS1000CML+, CNL+ and
    // DL+ - read as their "Digital Oscilloscopes Programming Guide" says (PG01-E02D, and the older revisions beside it). NOT TRIED ON
    // A SCOPE: written from the guides and held to a simulated one (the tests' SimulatedSiglentOlder) - "Test deep capture" on a
    // person's own scope is its proof.
    //
    // What differs from Rigol's, and how it is read:
    //
    //   - EVERY ANSWER ECHOES ITS COMMAND AND WRITES ITS UNIT ("C1:VDIV 5.00E-01V", "SARA 1.00 GSa/s", "TRMD AUTO") unless the scope
    //     was told otherwise ("CHDR OFF"), which CRT does not send: the header is taken off and the number read with its unit,
    //     either way (ScopeAnswers.WithoutHeader, Number).
    //   - THERE IS NO SCALE TO ASK FOR. The guide works it out from ordinary answers, and so does this: the model's "Read waveform
    //     scale" holds six questions - the points of the record, the sample rate, the volts a division, the offset, the trigger
    //     delay and the waveform reader's setup - asked one by one (AskAsync), and their answers are turned into Rigol's ten numbers
    //     (PreambleOf): volts = code x (volts a division / 25) - offset, the code a signed byte; the record lies across the screen,
    //     its middle the trigger delay from the trigger.
    //   - THE WAVEFORM READER'S "MODE" IS ITS WHOLE SETUP, "SP,<every which point>,NP,<how many>,FP,<the first>": the memory is
    //     read with "SP,1,NP,0,FP,0" - all of it - and before the screen's scale is asked the record's length is asked and SP set so
    //     that at most ScreenPointsAtMost points come (BeforeScreenScaleAsync). Thinned points are every n-th sample: a spike
    //     between two of them is not seen on CRT's live screen. The setup found is put back.
    //   - THE MEMORY IS READ WHOLE, IN ONE ANSWER ("C1:WF? DAT2": "The length of data is current memory depth"). The guides have
    //     the parameters to read a part, and no example of it; every program found reads it whole (ReadsInParts).
    //   - THE ANSWER WITH THE POINTS says some words before its block ("C1:WF DAT2,#9000000700...", "ALL,#9..." on older
    //     firmware) and ends in two line feeds - the connection passes over both (ScopeScpiClient).
    //   - THE MEMORY DEPTH IS A WORD ("14K", "140K", "1.4M", "14M"; "7K" to "7M" with both channels of a pair on), read as a number
    //     of points and written as the word. THE SDS1000CML+, CNL+ AND DL+ HAVE NO COMMAND FOR IT: their model has none, and CRT
    //     takes what the scope holds (ScopeCommands.SetsDepth).
    //   - THE TRIGGER: "TRSE?" answers its kind, channel and a pulse's width in one line ("GLIT,SR,C1,HT,PL,HV,1.00E-03S"), which
    //     the model's readings of each ask for; the slope of the edge, or of the pulse, is "C1:TRSL?". A pulse's width is written
    //     with its unit ("5uS"), a level and an offset in volts ("1.5V"), as the guide's examples are.
    //   - RUNNING IS A TRIGGER MODE ("TRMD AUTO"), as stopping is ("TRMD STOP") and a single acquisition: the mode found is put
    //     back, which makes the scope run again (SweepSetsRunning). Its state is the screen's word (Siglent.StatusOf).
    //   - SEVERAL COMMANDS IN ONE VALUE are sent as one line, "TRSE EDGE,SR,C1;C1:TRSL POS", as the older guides write them
    //     ("TRMD SINGLE;ARM;FRTR"): CRT splits a value only where the next command starts with ":" or "*".
    //
    // What the guides do not settle, for whoever tries it on a scope:
    //   - A FORCED TRIGGER ("FRTR") has a page only in the SDS1000CML's manual and a table row in the first SDS1000X and SDS2000
    //     ones; the newest guide has dropped it. Without it a pin that never triggers is captured only in the automatic mode.
    //   - THE SIGN OF THE TRIGGER DELAY: the two generations of the guide give a negative one opposite meanings. Taken as the
    //     newest says - the time of the screen's middle from the trigger. With the trigger in the middle it does not matter.
    //   - Whether the trigger delay is in the time of the points at all: the newest guide's formula has dropped it, an older one
    //     has it. It is taken in.
    //   - THE SDS1000CML+, CNL+ AND DL+: their manual has no formula and says the reader's setup "currently only support NP" - a
    //     scope that sends every point where a thinned record was asked for has them thinned here (PointsAsync). Whether they
    //     answer on a network port at all is not said anywhere.
    //   - Whether a record can be read while the scope runs, as the live screen does.
    // ###########################################################################################
    public sealed class SiglentOlderFamily : WaveformFamily
    {
        public static readonly SiglentOlderFamily Instance = new();

        public const string FamilyName = "Siglent older series";

        // The most points the live screen is thinned to.
        public const int ScreenPointsAtMost = 1_400;

        // "voltage value (V) = code value *(vdiv /25) - voffset."
        public const double CodesADivision = 25;

        // What each connection's scale last promised: how many points, of which record, every which of them.
        private static readonly ConditionalWeakTable<IScopeClient, ScreenRead> Screens = new();

        private SiglentOlderFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Siglent's older series";

        public override bool ReadsInParts => false;

        public override bool SweepSetsRunning => true;

        public override bool ScreenIsThinnedRecord => true;

        // "TRIG_SELECT EDGE,SR,C1" names its channel after the "SR" - which a model's own command may leave out: "Pairs may be ... restricted
        // to those variables to be changed".
        public override bool SetsTriggerChannel(string command) =>
            (command ?? string.Empty).Split(';').Any(part => SiglentOlderFamily.FieldAfter(part, "SR") is not null);

        public override TimeSpan StatusLookEvery => TimeSpan.FromMilliseconds(50);

        // Rigol's, less what these scopes have no command for - a waveform reader's channel, format and read range, and a mode of its
        // own for the screen - and less the memory depth, which the SDS1000CML+, CNL+ and DL+ cannot be asked or told.
        public override IReadOnlyList<ScopeCommand> Required { get; } =
        [
            .. DeepCaptureCommands.Required.Except(
            [
                ScopeCommand.QueryMemoryDepth, ScopeCommand.SetMemoryDepth,
                ScopeCommand.QueryWaveformSource, ScopeCommand.SetWaveformSource, ScopeCommand.WaveformFromChannel1,
                ScopeCommand.WaveformFromScreen,
                ScopeCommand.QueryWaveformFormat, ScopeCommand.SetWaveformFormat, ScopeCommand.WaveformAsBytes,
                ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart, ScopeCommand.QueryWaveformStop, ScopeCommand.SetWaveformStop,
            ]),
        ];

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } = new Dictionary<ScopeCommand, string>
        {
            [ScopeCommand.Identify] = "*IDN?",

            // In none of Siglent's guides - what every published Siglent model has, and has had since CRT 3.
            [ScopeCommand.DrainErrorQueue] = ":SYST:ERR?",
            [ScopeCommand.OperationComplete] = "*OPC?",
            [ScopeCommand.ClearStatistics] = "*CLS",
            [ScopeCommand.QueryActiveTrigger] = "SAMPLE_STATUS?",
            [ScopeCommand.Stop] = "STOP",
            [ScopeCommand.Single] = "TRIG_MODE SINGLE",
            [ScopeCommand.ForceTrigger] = "FORCE_TRIGGER",
            [ScopeCommand.Run] = "TRIG_MODE AUTO",
            [ScopeCommand.QueryTriggerMode] = "TRIG_SELECT?",
            [ScopeCommand.QueryTriggerLevel] = "C1:TRIG_LEVEL?",
            [ScopeCommand.SetTriggerLevel] = "C1:TRIG_LEVEL {0}",
            [ScopeCommand.QueryTriggerEdge] = "C1:TRIG_SLOPE?",
            [ScopeCommand.TriggerRisingEdge] = "TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE POS",
            [ScopeCommand.TriggerFallingEdge] = "TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE NEG",
            [ScopeCommand.QueryPulseTrigger] = "TRIG_SELECT?;C1:TRIG_SLOPE?",
            [ScopeCommand.QueryPulseWidthLonger] = "TRIG_SELECT?",
            [ScopeCommand.QueryPulseWidthShorter] = "TRIG_SELECT?",
            [ScopeCommand.TriggerHighPulseLonger] = "TRIG_SELECT GLIT,SR,C1,HT,PL,HV,{0};C1:TRIG_SLOPE POS",
            [ScopeCommand.TriggerHighPulseShorter] = "TRIG_SELECT GLIT,SR,C1,HT,PS,HV,{0};C1:TRIG_SLOPE POS",
            [ScopeCommand.TriggerLowPulseLonger] = "TRIG_SELECT GLIT,SR,C1,HT,PL,HV,{0};C1:TRIG_SLOPE NEG",
            [ScopeCommand.TriggerLowPulseShorter] = "TRIG_SELECT GLIT,SR,C1,HT,PS,HV,{0};C1:TRIG_SLOPE NEG",
            [ScopeCommand.QueryPulseTriggerLevel] = "C1:TRIG_LEVEL?",
            [ScopeCommand.SetPulseTriggerLevel] = "C1:TRIG_LEVEL {0}",
            [ScopeCommand.QueryEdgeTriggerSource] = "TRIG_SELECT?",
            [ScopeCommand.EdgeTriggerOnChannel1] = "TRIG_SELECT EDGE,SR,C1",
            [ScopeCommand.QueryPulseTriggerSource] = "TRIG_SELECT?",
            [ScopeCommand.PulseTriggerOnChannel1] = "TRIG_SELECT GLIT,SR,C1",
            [ScopeCommand.QueryTimeDiv] = "TIME_DIV?",
            [ScopeCommand.SetTimeDiv] = "TIME_DIV {0}",
            [ScopeCommand.QueryVoltsDiv] = "C1:VOLT_DIV?",
            [ScopeCommand.SetVoltsDiv] = "C1:VOLT_DIV {0}",
            [ScopeCommand.DumpImage] = "SCDP",
            [ScopeCommand.QueryMemoryDepth] = "MEMORY_SIZE?",
            [ScopeCommand.SetMemoryDepth] = "MEMORY_SIZE {0}",
            [ScopeCommand.QuerySampleRate] = "SAMPLE_RATE?",
            [ScopeCommand.QueryTriggerSweep] = "TRIG_MODE?",
            [ScopeCommand.SetTriggerSweep] = "TRIG_MODE {0}",
            [ScopeCommand.QueryTimeOffset] = "TRIG_DELAY?",
            [ScopeCommand.QueryChannelShown] = "C1:TRACE?",
            [ScopeCommand.QueryChannelOffset] = "C1:OFFSET?",
            [ScopeCommand.SetChannelOffset] = "C1:OFFSET {0}",
            [ScopeCommand.QueryChannelCoupling] = "C1:COUPLING?",

            // Its "mode" is the reader's whole setup: every which point, how many, from which.
            [ScopeCommand.QueryWaveformMode] = "WAVEFORM_SETUP?",
            [ScopeCommand.SetWaveformMode] = "WAVEFORM_SETUP {0}",
            [ScopeCommand.WaveformFromMemory] = "WAVEFORM_SETUP SP,1,NP,0,FP,0",

            // The record's points, the sample rate, the volts a division, the offset, the trigger delay and the reader's setup.
            [ScopeCommand.QueryWaveformPreamble] = "SAMPLE_NUM? C1;SAMPLE_RATE?;C1:VOLT_DIV?;C1:OFFSET?;TRIG_DELAY?;WAVEFORM_SETUP?",
            [ScopeCommand.QueryWaveformData] = "C1:WAVEFORM? DAT2",

            // No frequency counter: "CYMOMETER?" answers in three digits ("CYMT 1.00E+07Hz"), coarser than what CRT works out of the
            // points - a model may still name it, and it is read then (the channel it counts is the trigger's).
        };

        public override string Read(ScopeCommand query, string answer)
        {
            string text = (answer ?? string.Empty).Trim();
            string[] parts = [.. text.Split(';').Select(SiglentOlderFamily.WithoutHeaders)];
            string one = parts.Length > 0 ? parts[0] : string.Empty;

            return query switch
            {
                ScopeCommand.QueryActiveTrigger => Siglent.StatusOf(one),
                ScopeCommand.QueryTriggerMode => SiglentOlderFamily.TriggerTypeOf(one),
                ScopeCommand.QueryEdgeTriggerSource or ScopeCommand.QueryPulseTriggerSource or ScopeCommand.QueryCounterSource =>
                    Siglent.ChannelOf(SiglentOlderFamily.FieldAfter(one, "SR") ?? one),
                ScopeCommand.QueryPulseTrigger => SiglentOlderFamily.PulseOf(parts) ?? text,
                ScopeCommand.QueryPulseWidthLonger or ScopeCommand.QueryPulseWidthShorter => SiglentOlderFamily.PulseWidthOf(one) ?? one,
                ScopeCommand.QueryMemoryDepth => ScopeAnswers.Number(one, prefixedByItself: true),
                ScopeCommand.QueryChannelShown => Siglent.ShownOf(one),
                ScopeCommand.QueryChannelCoupling => SiglentOlderFamily.CouplingOf(one),
                ScopeCommand.QueryWaveformMode => SiglentOlderFamily.SetupOf(one),
                ScopeCommand.QueryWaveformPreamble => SiglentOlderFamily.PreambleOf(parts) ?? text,
                ScopeCommand.QueryTriggerLevel or ScopeCommand.QueryPulseTriggerLevel or ScopeCommand.QueryTimeDiv or ScopeCommand.QueryVoltsDiv
                    or ScopeCommand.QuerySampleRate or ScopeCommand.QueryTimeOffset or ScopeCommand.QueryChannelOffset
                    or ScopeCommand.QueryCounterValue => ScopeAnswers.Number(one),
                ScopeCommand.Identify or ScopeCommand.OperationComplete or ScopeCommand.DrainErrorQueue => text,
                _ => one,
            };
        }

        public override string Write(ScopeCommand set, string value) => set switch
        {
            ScopeCommand.SetMemoryDepth => Siglent.DepthWord(value, "K"),
            ScopeCommand.SetTriggerLevel or ScopeCommand.SetPulseTriggerLevel or ScopeCommand.SetChannelOffset => SiglentOlderFamily.Volts(value),
            ScopeCommand.TriggerHighPulseLonger or ScopeCommand.TriggerHighPulseShorter or ScopeCommand.TriggerLowPulseLonger
                or ScopeCommand.TriggerLowPulseShorter => SiglentOlderFamily.Seconds(value),
            _ => value,
        };

        // An answer less its header - and less the one a guide's example shows after a space of its own ("C1: VDIV 50MV").
        internal static string WithoutHeaders(string answer) => ScopeAnswers.WithoutHeader(ScopeAnswers.WithoutHeader(answer));

        // The field after `name` in a line of pairs: "EDGE,SR,C1,HT,OFF" has "C1" after "SR" - null where it has none.
        internal static string? FieldAfter(string line, string name)
        {
            string[] fields = [.. line.Split(',').Select(field => field.Trim())];
            int at = Array.FindIndex(fields, field => string.Equals(field, name, StringComparison.OrdinalIgnoreCase));

            return at >= 0 && at + 1 < fields.Length ? fields[at + 1] : null;
        }

        // What it triggers on, from the first field: "EDGE", and "GLIT" - its pulse by width - as Rigol's "PULS"; another as said.
        internal static string TriggerTypeOf(string line)
        {
            string kind = line.Split(',')[0].Trim();

            return ScopeAnswers.Is(kind, "EDGE") ? ScopeAnswers.Edge
                : ScopeAnswers.Is(kind, "GLIT") ? ScopeAnswers.Pulse
                : kind;
        }

        // The trigger's line and the slope's answer as a pulse of Rigol's: "PL" larger and "PS" smaller than a width, of a positive
        // or a negative pulse - null for a pulse between two widths, outside them or equal to one, and for no pulse.
        internal static string? PulseOf(IReadOnlyList<string> parts)
        {
            if (parts.Count != 2 || !ScopeAnswers.Is(parts[0].Split(',')[0], "GLIT"))
            {
                return null;
            }

            string kind = SiglentOlderFamily.FieldAfter(parts[0], "HT") ?? string.Empty;
            bool? longer = ScopeAnswers.Is(kind, "PL") ? true : ScopeAnswers.Is(kind, "PS") ? false : null;
            bool? high = ScopeAnswers.Is(parts[1], "POS") ? true : ScopeAnswers.Is(parts[1], "NEG") ? false : null;

            return high is bool isHigh && longer is bool isLonger ? ScopeAnswers.PulseOf(isHigh, isLonger) : null;
        }

        // A pulse's width, "HV" - of a pulse trigger alone: an edge's line has its holdoff time there ("EDGE,SR,C1,HT,TI,HV,1.43uS"), or
        // nothing. Null for a line that says none.
        internal static string? PulseWidthOf(string line) =>
            SiglentOlderFamily.TriggerTypeOf(line) == ScopeAnswers.Pulse && SiglentOlderFamily.FieldAfter(line, "HV") is { } width
                ? ScopeAnswers.Number(width)
                : null;

        // "D1M" and "D50" are DC, "A1M" and "A50" AC - by their impedance too, which CRT does not read.
        internal static string CouplingOf(string answer) =>
            answer.StartsWith('D') || answer.StartsWith('d') ? "DC"
            : answer.StartsWith('A') || answer.StartsWith('a') ? "AC"
            : answer;

        // The reader's setup with no spaces in it, as it is sent back: "SP, 4, NP, 1000, FP, 0" is "SP,4,NP,1000,FP,0".
        internal static string SetupOf(string answer) => string.Concat(answer.Where(letter => !char.IsWhiteSpace(letter)));

        // ###########################################################################################
        // THE SCALE, from the six answers - the record's points, the sample rate, the volts a division, the offset, the trigger
        // delay and the reader's setup - as Rigol's ten numbers; null where any of them is none. The points sent are the record's
        // every SP-th from FP on, NP of them at most (0 for all).
        // ###########################################################################################
        internal static string? PreambleOf(IReadOnlyList<string> parts)
        {
            if (parts.Count != 6
                || !ScopeAnswers.TryNumber(parts[0], prefixedByItself: true, out double points) || !(points >= 0) || points > int.MaxValue
                || !ScopeAnswers.TryNumber(parts[1], prefixedByItself: false, out double rate) || !(rate > 0)
                || !ScopeAnswers.TryNumber(parts[2], prefixedByItself: false, out double voltsDivision) || !(voltsDivision > 0)
                || !ScopeAnswers.TryNumber(parts[3], prefixedByItself: false, out double offset)
                || !ScopeAnswers.TryNumber(parts[4], prefixedByItself: false, out double delay)
                || SiglentOlderFamily.SetupNumbers(parts[5]) is not (long every, long atMost, long from))
            {
                return null;
            }

            long record = (long)points;
            long step = Math.Max(1, every);
            long there = Math.Max(0, (record - from + step - 1) / step);
            long sent = atMost > 0 ? Math.Min(atMost, there) : there;
            double between = 1 / rate;
            double voltsACode = voltsDivision / CodesADivision;

            // The record lies across the screen, whose middle is the delay from the trigger.
            double first = delay - (record * between / 2) + (from * between);

            return ScopeAnswers.Preamble(sent, between * step, first, 0, voltsACode, offset / voltsACode, Siglent.MiddleCode);
        }

        // "SP,4,NP,1000,FP,0" as its three numbers - one it does not name is 0, as the scope has it after power-on; null where a
        // number named is none.
        internal static (long Every, long AtMost, long From)? SetupNumbers(string setup)
        {
            long Of(string name) =>
                SiglentOlderFamily.FieldAfter(setup, name) is not { } field ? 0
                : long.TryParse(field, NumberStyles.Integer, CultureInfo.InvariantCulture, out long number) && number >= 0 ? number
                : -1;

            (long every, long atMost, long from) = (Of("SP"), Of("NP"), Of("FP"));

            return every < 0 || atMost < 0 || from < 0 ? null : (every, atMost, from);
        }

        // A number of volts as the guide's examples write one: "1.5V" - the value as it was where it is no number.
        internal static string Volts(string value) =>
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double volts) && double.IsFinite(volts)
                ? (volts == 0 ? 0 : volts).ToString("0.##########", CultureInfo.InvariantCulture) + "V"
                : value;

        // A time as the guide's examples write one, with the unit it reads best in: "5uS", "1.43uS", "2.8mS" - the value as it was
        // where it is no number.
        internal static string Seconds(string value)
        {
            if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double seconds) || !double.IsFinite(seconds) || seconds < 0)
            {
                return value;
            }

            (double by, string unit) = seconds >= 1 ? (1.0, "S") : seconds >= 1e-3 ? (1e3, "mS") : seconds >= 1e-6 ? (1e6, "uS") : (1e9, "nS");

            return (seconds * by).ToString("0.######", CultureInfo.InvariantCulture) + unit;
        }

        // ###########################################################################################
        // The model's `query`, every question of its value asked on its own (QuestionsOf) and the answers read as one. THE SCALE is put
        // together from its six answers, and what it promises - how many points, of which record, every which of them - is kept for
        // the points that follow (PointsAsync).
        // ###########################################################################################
        public override async Task<string> AskAsync(IScopeClient scope, ScopeCommands commands, ScopeCommand query, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (query != ScopeCommand.QueryWaveformPreamble)
            {
                return await base.AskAsync(scope, commands, query, cancellationToken).ConfigureAwait(false);
            }

            string[] answers = await this.AskEachAsync(scope, commands[query], cancellationToken).ConfigureAwait(false);

            if (answers.Length == 0)
            {
                return string.Empty;
            }

            string[] parts = [.. answers.Select(SiglentOlderFamily.WithoutHeaders)];
            string? preamble = SiglentOlderFamily.PreambleOf(parts);

            if (preamble is null || WaveformPreamble.TryParse(preamble) is not { } scale)
            {
                return string.Join(";", answers);
            }

            ScreenRead screen = Screens.GetOrCreateValue(scope);
            screen.Record = ScopeAnswers.TryNumber(parts[0], prefixedByItself: true, out double record) ? (long)record : 0;
            screen.Promised = scale.Points;
            screen.Every = Math.Max(1, SiglentOlderFamily.SetupNumbers(parts[5])?.Every ?? 1);
            return preamble;
        }

        // These scopes' commands start with no colon: a value's questions are split at every ";".
        public override IReadOnlyList<string> QuestionsOf(string value) =>
            (value ?? string.Empty).Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        // ###########################################################################################
        // The points - signed bytes, 128 added to each. A SCREEN'S READ THAT BRINGS THE WHOLE RECORD where a thinned one was asked
        // for is of a scope that does not thin ("This command currently only support NP", the SDS1000CML's manual): its points are
        // thinned here, every which one the scale said, so that they are the points the scale is of.
        // ###########################################################################################
        public override async Task<byte[]?> PointsAsync(
            IScopeClient scope, ScopeCommands commands, (long First, long Count)? range, CancellationToken cancellationToken)
        {
            byte[]? codes = await base.PointsAsync(scope, commands, range, cancellationToken).ConfigureAwait(false);

            return codes is not null && range is null && Screens.TryGetValue(scope, out ScreenRead? screen)
                   && screen.Every > 1 && screen.Promised < screen.Record && codes.Length == screen.Record
                ? SiglentOlderFamily.EveryNth(codes, screen.Every, screen.Promised)
                : codes;
        }

        // Every `every`-th of `codes` from the first on, `count` of them at most.
        internal static byte[] EveryNth(byte[] codes, long every, long count)
        {
            var thinned = new byte[Math.Min(count, (codes.Length + every - 1) / every)];

            for (int i = 0; i < thinned.Length; i++)
            {
                thinned[i] = codes[i * every];
            }

            return thinned;
        }

        protected override byte[] CodesOf(byte[] payload) => Siglent.Unsigned(payload);

        // Nothing is set yet: the setup found is asked, to be put back - the screen's own is set as its scale is asked.
        public override async Task<IReadOnlyList<ScopeSetting>> PrepareScreenAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(commands);

            string setup = await this.AskAsync(scope, commands, ScopeCommand.QueryWaveformMode, cancellationToken).ConfigureAwait(false);

            return setup.Length == 0 ? [] : [commands.Setting(ScopeCommand.SetWaveformMode, ScopeCommand.QueryWaveformMode, setup)];
        }

        // ###########################################################################################
        // BEFORE THE SCREEN'S SCALE IS ASKED: the record's length asked - the first question of the scale's - and the reader set to
        // every n-th point of all of it, so that at most ScreenPointsAtMost come.
        // ###########################################################################################
        public override async Task BeforeScreenScaleAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (!commands.Has(ScopeCommand.SetWaveformMode))
            {
                return;
            }

            // The record's length is the first of the scale's questions.
            if (this.QuestionsOf(commands[ScopeCommand.QueryWaveformPreamble]) is not [string first, ..])
            {
                return;
            }

            string answer = await scope.QueryLineAsync(first, cancellationToken).ConfigureAwait(false) ?? string.Empty;

            if (!ScopeAnswers.TryNumber(SiglentOlderFamily.WithoutHeaders(answer), prefixedByItself: true, out double record))
            {
                return;
            }

            long every = Siglent.ThinnedBy((long)record, ScreenPointsAtMost);

            await WaveformFamily.SendAllAsync(
                    scope, commands.Fill(ScopeCommand.SetWaveformMode, $"SP,{every.ToString(CultureInfo.InvariantCulture)},NP,0,FP,0"), cancellationToken)
                .ConfigureAwait(false);
        }

        // What a connection's scale last promised: how many points, of a record of how many, every which of them.
        private sealed class ScreenRead
        {
            public long Record { get; set; }

            public long Promised { get; set; }

            public long Every { get; set; } = 1;
        }
    }
}
