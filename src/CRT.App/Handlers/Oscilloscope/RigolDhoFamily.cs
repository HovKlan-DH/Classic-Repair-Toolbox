using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // RIGOL'S DHO AND MHO SERIES - DHO800, DHO900, DHO1000, DHO4000 and MHO900 - read as their programming guides say (DHO800/DHO900
    // PGA39106-1110, DHO1000/DHO4000 PGA34101-1110, MHO900 PGA461012-1110). NOT TRIED ON A SCOPE BY CRT: written from the guides and from
    // what others measured on a DHO814 (firmware 00.01.05), and held to a simulated one (the tests' SimulatedRigolDho) - "Test deep
    // capture" on a person's own scope is its proof. They were read as the DS series until the second opinion on the commands
    // (2026-12-23), which found two places where that goes past their guides:
    //
    //   - THE MEMORY DEPTH IS ANSWERED IN A SPELLING IT DOES NOT TAKE: "the query returns the memory depth in scientific notation"
    //     ("1.000E+6", a DHO814 "1.0000E+05"), where it is set by "100k", "100000" or "1e5" - and the DHO814 was measured to refuse
    //     its own answer. So it is read and written as plain digits (Read, Write), or a depth put back as it was said would not go
    //     back - and "Test deep capture" never pass.
    //   - ON "AUTO" IT ANSWERS THE DEPTH IT PICKED ("6.2500E+05"), never "AUTO", and picks another as its time per division is turned. A
    //     depth that is on no list - the guides' or the model's own "Memory depths" - can only be such a one, and "AUTO" is what puts
    //     it back (WriteBack); one that happens to be on a list is put back as that depth, and stays it - nothing tells the two apart,
    //     so whoever is at the scope is told (SaidOfDepth). A capture sets its depth even where it is the one answered (DepthMayBeItsOwn),
    //     a depth not taken back is put back as "AUTO" (Otherwise: the lists differ by series - the MHO900's has no 5M), and a depth
    //     that is neither the one found nor the capture's is the scope's own again - as any is on "AUTO" (IsDepthBack).
    //   - THE MEMORY'S SCALE MAY COUNT THE READ RANGE, not the memory: measured so on the DHO814 ("In RAW mode the preamble's points is the
    //     STARt..STOP window"), whose range is the screen's 1 to 1,000 as a capture begins. So "Waveform from the memory" sets the range
    //     to the whole memory before the scale is asked - its "{0}" the depth the scope says it has then (ScaleCountsTheRange).
    //
    // Everything else is answered as the DS series answers it: the trigger's status, the ten numbers of the scale, unsigned bytes, 25
    // codes a division. A PULSE TRIGGER is said in two parts on these (":TRIGger:PULSe:POLarity" and ":WHEN") - which CRT does not read,
    // so their models have no pulse commands, and a scope found on one reads as another kind of trigger.
    // ###########################################################################################
    public sealed class RigolDhoFamily : WaveformFamily
    {
        public const string FamilyName = "Rigol DHO";

        // What sets the memory depth to follow the time per division.
        internal const string Automatic = "AUTO";

        // Every depth the guides list for one series or another, one channel on.
        private static readonly long[] GuidesDepths =
        [
            1_000, 10_000, 100_000, 1_000_000, 5_000_000, 10_000_000, 25_000_000, 50_000_000, 100_000_000, 125_000_000, 200_000_000, 250_000_000,
            500_000_000,
        ];

        // The pulse trigger's commands, which the DS series' are none of on a DHO.
        private static readonly ScopeCommand[] NoPulse =
        [
            ScopeCommand.QueryPulseTrigger, ScopeCommand.QueryPulseWidthLonger, ScopeCommand.QueryPulseWidthShorter,
            ScopeCommand.TriggerHighPulseLonger, ScopeCommand.TriggerHighPulseShorter, ScopeCommand.TriggerLowPulseLonger,
            ScopeCommand.TriggerLowPulseShorter, ScopeCommand.QueryPulseTriggerLevel, ScopeCommand.SetPulseTriggerLevel,
            ScopeCommand.QueryPulseTriggerSource, ScopeCommand.PulseTriggerOnChannel1,
        ];

        // After the lists above, which its commands are made from as it is.
        public static readonly RigolDhoFamily Instance = new();

        private RigolDhoFamily()
        {
        }

        public override string Name => FamilyName;

        public override string Makers => "Rigol's DHO and MHO series";

        public override IReadOnlyDictionary<ScopeCommand, string> Commands { get; } =
            new Dictionary<ScopeCommand, string>(RigolDsCommands.Commands.Where(pair => !NoPulse.Contains(pair.Key)))
            {
                [ScopeCommand.QueryTriggerLevel] = ":TRIGger:EDGE:LEVel?",
                [ScopeCommand.SetTriggerLevel] = ":TRIGger:EDGE:LEVel {0}",
                [ScopeCommand.QueryTriggerEdge] = ":TRIGger:EDGE:SLOPe?",
                [ScopeCommand.TriggerRisingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGE:SLOPe POSitive",
                [ScopeCommand.TriggerFallingEdge] = ":TRIGger:MODE EDGE;:TRIGger:EDGE:SLOPe NEGative",
                [ScopeCommand.QueryEdgeTriggerSource] = ":TRIGger:EDGE:SOURce?",
                [ScopeCommand.EdgeTriggerOnChannel1] = ":TRIGger:EDGE:SOURce CHANnel1",
                [ScopeCommand.QueryTimeOffset] = ":TIMebase:MAIN:OFFSet?",
                [ScopeCommand.WaveformFromMemory] = ":WAVeform:MODE RAW;:WAVeform:STARt 1;:WAVeform:STOP {0}",
            };

        // The depth in plain digits - everything else as the DS series answers it.
        public override string Read(ScopeCommand query, string answer) =>
            query == ScopeCommand.QueryMemoryDepth ? RigolDhoFamily.Plain(answer) : base.Read(query, answer);

        public override string Write(ScopeCommand set, string value) =>
            set == ScopeCommand.SetMemoryDepth ? RigolDhoFamily.Plain(value) : base.Write(set, value);

        public override string WriteBack(ScopeCommand set, string value, IReadOnlyList<long> depths) =>
            set == ScopeCommand.SetMemoryDepth && RigolDhoFamily.IsItsOwnPick(value, depths) ? Automatic : this.Write(set, value);

        public override bool DepthMayBeItsOwn => true;

        public override bool ScaleCountsTheRange => true;

        public override bool MemoryIsItsDepth => true;

        // Found on "AUTO", it is on "AUTO" again whatever that picks now - the capture's own depth too. Found at a depth of a list, it may
        // have been on it all the same: told by its not being the capture's depth any more.
        public override bool IsDepthBack(string found, string given, string now, IReadOnlyList<long> depths) =>
            ScopeSnapshot.SameAnswer(found, now) || !ScopeSnapshot.SameAnswer(given, now) || RigolDhoFamily.IsItsOwnPick(found, depths);

        public override string SaidOfDepth(string found, string now, IReadOnlyList<long> depths) =>
            !RigolDhoFamily.TryPoints(now, out long points) ? string.Empty
            : !RigolDhoFamily.IsItsOwnPick(found, depths) && ScopeSnapshot.SameAnswer(found, now)
                ? $"Its memory depth is {VirtualScopeWording.DepthText(points)} again - if the scope was on \"Auto\", set it to \"Auto\" there: it answers " +
                  "the same either way."
                : $"Its memory depth is on \"Auto\" again, which picks {VirtualScopeWording.DepthText(points)} now.";

        public override string? Otherwise(ScopeCommand set) => set == ScopeCommand.SetMemoryDepth ? Automatic : base.Otherwise(set);

        // Whether a depth answered is on no list, the guides' or the model's own - so what it picked by itself.
        private static bool IsItsOwnPick(string answer, IReadOnlyList<long> depths) =>
            RigolDhoFamily.TryPoints(answer, out long points) && !GuidesDepths.Contains(points) && !depths.Contains(points);

        // "1.0000E+05" as "100000" - an answer that is no whole number as it is ("AUTO" itself).
        private static string Plain(string answer) =>
            RigolDhoFamily.TryPoints(answer, out long points) ? points.ToString(CultureInfo.InvariantCulture) : (answer ?? string.Empty).Trim();

        private static bool TryPoints(string answer, out long points)
        {
            bool isWhole = double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                           && number is >= 0 and < 1e15 && Math.Abs(number - Math.Round(number)) < 1e-6;

            points = isWhole ? (long)Math.Round(number) : 0;
            return isWhole;
        }
    }
}
