using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A KEYSIGHT INFINIIVISION 2000 X AS ITS PROGRAMMER'S GUIDE SAYS IT ANSWERS (v02.60) - typed from the guide, not from CRT's reading
// of it (KeysightFamily):
//
//   - no trigger status in a word: ":OPERegister:CONDition?" has its Run bit (8) set while it runs or a single acquisition is not
//     done, and its Wait Trig bit (32) while that one waits; ":TER?" answers 1 ONCE after a trigger, then 0;
//   - ":SINGle" forces its sweep to NORMal (the X-Series), and one that never triggers waits until ":TRIGger:FORCe";
//   - its memory depth is asked (":ACQuire:POINts?"), never set; a record of 100,000 points, sent WHOLE in one answer, only while
//     stopped and in RAW mode - as many of them as ":WAVeform:POINts" asks for, of the guide's list - else the 1,000 points of its
//     measurement record;
//   - the preamble's y origin is the volts in the middle of the screen, as channel 1's offset is: 3 V, so 0 V is three divisions
//     under the middle;
//   - its bytes are SIGNED until ":WAVeform:UNSigned 1" was sent;
//   - 10 divisions across, 8 down, 32 codes a division; 1 MB/s of its own clock.
// ###########################################################################################
internal sealed class SimulatedKeysight : SimulatedScope
{
    public const int Record = 100_000;

    public static readonly DeepMemoryProfile Profile =
        new(KeysightFamily.FamilyName, [100_000, 200_000, 500_000, 1_000_000], 10, 2e9, 1_000_000, 1_000_000);

    // A model read as Keysight's, every command the family's own.
    public static MainDocument.OscilloscopeRow Model => KeysightFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Keysight",
        SeriesOrModel = "InfiniiVision 2000 X",
        WaveformReading = KeysightFamily.FamilyName,
        MemoryDepths = "100k,200k,500k,1M",
        FastestSampleRate = "2GSa/s",
        PointsPerRead = "1M",
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    private static readonly int[] ScreenPoints = [100, 250, 500, 1000];

    private static readonly int[] MemoryPoints = [100, 250, 500, 1000, 2000, 5000, 10_000, 20_000, 50_000, 100_000, 200_000, 500_000, 1_000_000];

    public Dictionary<string, string> State { get; } = new()
    {
        [":TRIGger:SWEep?"] = "AUTO",
        [":WAVeform:SOURce?"] = "CHAN1",
        [":WAVeform:POINts:MODE?"] = "NORM",
        [":WAVeform:FORMat?"] = "BYTE",
        [":WAVeform:UNSigned?"] = "0",
        [":WAVeform:POINts?"] = "1000",
        [":TIMebase:SCALe?"] = "+5.00E-06",
        [":TIMebase:POSition?"] = "+0.0E+00",
        [":TRIGger:MODE?"] = "EDGE",
        [":TRIGger:EDGE:SOURce?"] = "CHAN1",
        [":TRIGger:EDGE:LEVel?"] = "+7.50000E-01",
        [":TRIGger:EDGE:SLOPe?"] = "POS",
        [":TRIGger:GLITch:SOURce?"] = "CHAN1",
        [":TRIGger:GLITch:LEVel?"] = "+7.50000E-01",
        [":TRIGger:GLITch:POLarity?"] = "POS",
        [":TRIGger:GLITch:QUALifier?"] = "GRE",
        [":TRIGger:GLITch:GREaterthan?"] = "+1.00E-06",
        [":TRIGger:GLITch:LESSthan?"] = "+2.00E-06",
        [":CHANnel1:DISPlay?"] = "1",
        [":CHANnel1:SCALe?"] = "+1.00E+00",
        [":CHANnel1:OFFSet?"] = "+3.00000E+00",
        [":CHANnel1:COUPling?"] = "DC",
        [":ACQuire:POINts?"] = "+100000",
    };

    public bool Running { get; private set; } = true;

    // The older 6000 Series: ":SINGle" leaves the sweep as it is, and there is no command forcing a trigger.
    public bool IsNotXSeries { get; set; }

    // How many looks at the operation register a single acquisition has had - none armed below 0.
    private int thisLooksSinceSingle = -1;
    private bool thisForced;
    private bool thisTriggerEvent;

    // Whether the sweep's own triggers, with nothing crossing the level, count as trigger events - the guide says only that a "1" is
    // a trigger that has occurred.
    public bool AutoTriggersAreEvents { get; set; }

    // The trigger event register: set by every trigger while it runs, and kept until ":TER?" reads it - the guide has nothing else
    // clearing it but "*CLS", neither stopping nor arming a single acquisition.
    private bool TriggersNow => this.Running && (!this.NeverTriggers || this.AutoTriggersAreEvents);

    protected override void Take(string command)
    {
        this.thisTriggerEvent |= this.TriggersNow;

        switch (command)
        {
            case ":RUN":
                this.Running = true;
                this.thisLooksSinceSingle = -1;
                return;
            case ":STOP":
                this.Running = false;
                this.thisLooksSinceSingle = -1;
                return;
            case ":SINGle":
                this.Running = false;
                this.thisLooksSinceSingle = 0;
                this.thisForced = false;
                if (!this.IsNotXSeries)
                {
                    this.State[":TRIGger:SWEep?"] = "NORM";
                }

                return;
            case ":TRIGger:FORCe" when !this.IsNotXSeries:
                this.thisForced = true;
                return;
        }

        (string header, string value) = Split(command);

        if (value.Length == 0)
        {
            throw new InvalidOperationException($"The simulated Keysight knows no command \"{command}\"");
        }

        if (header == ":WAVeform:POINts")
        {
            // A number of the mode's own list - anything else is not taken.
            int[] allowed = this.IsScreenMode ? ScreenPoints : MemoryPoints;
            if (int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int points) && allowed.Contains(points))
            {
                this.State[":WAVeform:POINts?"] = value;
            }

            return;
        }

        if (!this.State.ContainsKey(header + "?"))
        {
            throw new InvalidOperationException($"The simulated Keysight knows no command \"{command}\"");
        }

        this.State[header + "?"] = Short(value);

        // Back with its measurement record, it sends no more than that holds.
        if (header == ":WAVeform:POINts:MODE" && this.IsScreenMode && this.Asked > 1000)
        {
            this.State[":WAVeform:POINts?"] = "1000";
        }
    }

    protected override string Answer(string query)
    {
        switch (query)
        {
            // Answered in some 5 ms of its own clock.
            case "*OPC?":
                this.Now += TimeSpan.FromMilliseconds(5);
                return "1";

            case ":SYSTem:ERRor?":
                return "+0,\"No error\"";

            case ":OPERegister:CONDition?":
                return this.Condition();

            // Cleared by reading it.
            case ":TER?":
                bool triggered = this.thisTriggerEvent || this.TriggersNow;
                this.thisTriggerEvent = false;
                return triggered ? "+1" : "+0";

            case ":ACQuire:SRATe?":
                return Nr3(2e9);

            case ":WAVeform:POINts?":
                return "+" + this.Points.ToString(CultureInfo.InvariantCulture);

            case ":WAVeform:PREamble?":
                return this.Preamble();

            default:
                return this.State.TryGetValue(query, out string? answer)
                    ? answer
                    : throw new InvalidOperationException($"The simulated Keysight knows no question \"{query}\"");
        }
    }

    // Its low level under the foot of the screen: "0x01: Clipped low", where 0x00 is "Hole. Locations where data has not yet been
    // acquired" and 0xFF "Clipped high" (2000 X p735, 6000 X p1520, 6000 Series p643).
    public bool IsClippedLow { get; init; }

    // A few points nothing was measured at - the first two, and one of every 97.
    public bool HasHoles { get; init; }

    // Nothing measured on channel 1 at all: every point a hole.
    public bool HasMeasuredNothing { get; init; }

    protected override byte[] Block(string query)
    {
        if (query != ":WAVeform:DATA?")
        {
            throw new InvalidOperationException($"The simulated Keysight sends no block for \"{query}\"");
        }

        int points = this.Points;
        bool unsigned = this.State[":WAVeform:UNSigned?"] == "1";
        var data = new byte[points];

        // The record's points, as many as asked for, evenly taken from it: 0 V at code 32 and 5 V at code 192, with 3 V in the middle.
        long every = this.SendsMemory ? Record / points : 1;
        for (int i = 0; i < points; i++)
        {
            int code = IsHigh(i * every) ? 192 : this.IsClippedLow ? 1 : 32;
            bool isHole = this.HasMeasuredNothing || (this.HasHoles && (i < 2 || i % 97 == 5));
            data[i] = isHole ? (byte)0 : (byte)(unsigned ? code : code - 128);
        }

        this.Now += TimeSpan.FromSeconds(points / 1_000_000.0);
        return BlockOf(data, 8);
    }

    // One look at the operation register: a single acquisition waits (Run and Wait Trig), triggers, fills and is done.
    private string Condition()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return this.Running ? "+8" : "+0";
        }

        int look = this.thisLooksSinceSingle;

        if (look == 0 || (this.NeverTriggers && !this.thisForced))
        {
            this.thisLooksSinceSingle = 1;
            return "+40";
        }

        this.thisLooksSinceSingle++;

        if (look == 1)
        {
            this.thisTriggerEvent = true;
            return "+8";
        }

        if (look == 2)
        {
            return "+8";
        }

        return "+0";
    }

    private bool IsScreenMode => this.State[":WAVeform:POINts:MODE?"] == "NORM";

    private bool IsStopped => !this.Running && (this.thisLooksSinceSingle < 0 || this.thisLooksSinceSingle > 3);

    // The raw record only while stopped, and asked for.
    private bool SendsMemory => !this.IsScreenMode && this.IsStopped;

    private int Asked => int.Parse(this.State[":WAVeform:POINts?"], CultureInfo.InvariantCulture);

    private int Points => Math.Min(this.Asked, this.SendsMemory ? Record : 1000);

    private string Preamble()
    {
        double timeDiv = NumberOf(this.State[":TIMebase:SCALe?"]);
        double voltsDiv = NumberOf(this.State[":CHANnel1:SCALe?"]);
        double position = NumberOf(this.State[":TIMebase:POSition?"]);
        double offset = NumberOf(this.State[":CHANnel1:OFFSet?"]);
        int points = this.Points;

        return string.Join(
            ",",
            "+0",
            "+0",
            "+" + points.ToString(CultureInfo.InvariantCulture),
            "+1",
            Nr3(10 * timeDiv / points),
            Nr3(position - (5 * timeDiv)),
            "+0",
            Nr3(8 * voltsDiv / 256),
            Nr3(offset),
            "+128");
    }
}
