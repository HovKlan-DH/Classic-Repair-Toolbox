using System.Buffers.Binary;
using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A ROHDE & SCHWARZ MXO 4 AS ITS USER MANUAL SAYS IT ANSWERS (v20) - typed from the manual, not from CRT's reading of it
// (RohdeSchwarzMxoFamily):
//
//   - no acquisition state in a word: "STATus:OPERation:CONDition?" reads 16 while it measures, 48 once it waits for the trigger,
//     112 once triggered and 96 when a single acquisition has ended - the manual's own example; in the normal trigger mode a pin
//     that never triggers stays at 48 until "TRIGger:FORCe";
//   - "ACQuire:POINts <n>" has an effect ONLY in the manual record length mode; automatic as found, with 20,000 points;
//   - its points come as "FORMat:DATA" says - ASCII as found, which is no block - as volts, four bytes each, least significant
//     byte first, once it is "REAL,32"; "CHANnel1:DATA:VALues? <skip>,<points>" sends a part of the record, with no parameters
//     all of it;
//   - there are no "screen's points": what comes is the record, whatever its length;
//   - its scale is the header alone - first time, last time, points, values a point;
//   - the middle of the screen shows the offset less the position times the scale: 3.04 V and 0.04 divisions are 3 V;
//   - 10 divisions across; 4 MB/s of its own clock.
// ###########################################################################################
internal sealed class SimulatedRohdeSchwarzMxo : SimulatedScope
{
    public static readonly DeepMemoryProfile Profile =
        new(RohdeSchwarzMxoFamily.FamilyName, [100_000, 200_000, 500_000, 1_000_000], 10, 5e9, 50_000, 4_000_000);

    public static MainDocument.OscilloscopeRow Model => RohdeSchwarzMxoFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Rohde & Schwarz",
        SeriesOrModel = "MXO 4",
        WaveformReading = RohdeSchwarzMxoFamily.FamilyName,
        MemoryDepths = "100k,200k,500k,1M",
        ScreenDivisionsDown = "10",
        FastestSampleRate = "5GSa/s",
        PointsPerRead = "50k",
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    public Dictionary<string, string> State { get; } = new()
    {
        ["TRIGger:MODE?"] = "AUTO",
        ["TRIGger:EVENt1:TYPE?"] = "EDGE",
        ["TRIGger:EVENt1:EDGE:SLOPe?"] = "POS",
        ["TRIGger:EVENt1:LEVel1?"] = "0.75",
        ["TRIGger:EVENt1:SOURce?"] = "C1",
        ["TRIGger:EVENt1:WIDTh:POLarity?"] = "POS",
        ["TRIGger:EVENt1:WIDTh:RANGe?"] = "WITH",
        ["TRIGger:EVENt1:WIDTh:WIDTh?"] = "1E-06",
        ["TIMebase:SCALe?"] = "5E-06",
        ["TIMebase:HORizontal:POSition?"] = "0",
        ["CHANnel1:SCALe?"] = "1",
        ["CHANnel1:OFFSet?"] = "3.04",
        ["CHANnel1:POSition?"] = "0.04",
        ["CHANnel1:STATe?"] = "1",
        ["CHANnel1:COUPling?"] = "DCL",
        ["ACQuire:POINts:MODE?"] = "AUTO",
        ["ACQuire:POINts?"] = "20000",
        ["FORMat:DATA?"] = "ASC,0",
        ["FORMat:BORDer?"] = "LSBF",
        ["EXPort:WAVeform:SCOPe?"] = "DISP",
    };

    public bool Running { get; private set; } = true;

    private int thisLooksSinceSingle = -1;
    private bool thisForced;

    protected override void Take(string sent)
    {
        string command = sent.TrimStart(':');

        switch (command)
        {
            case "RUN":
                this.Running = true;
                this.thisLooksSinceSingle = -1;
                return;
            case "STOP":
                this.Running = false;
                this.thisLooksSinceSingle = -1;
                return;
            case "SINGle":
                this.Running = false;
                this.thisLooksSinceSingle = 0;
                this.thisForced = false;
                return;
            case "TRIGger:FORCe":
                this.thisForced = true;
                return;
        }

        (string header, string value) = Split(command);

        switch (header)
        {
            // "Sets the record length, if ACQuire:POINts:MODE is set to MANual."
            case "ACQuire:POINts":
                if (this.State["ACQuire:POINts:MODE?"] == "MAN")
                {
                    this.State["ACQuire:POINts?"] = long.Parse(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
                }

                return;

            case "ACQuire:POINts:MODE":
                this.State["ACQuire:POINts:MODE?"] = Short(value);
                if (Short(value) == "AUTO")
                {
                    this.State["ACQuire:POINts?"] = "20000";
                }

                return;
        }

        if (value.Length == 0 || !this.State.ContainsKey(header + "?"))
        {
            throw new InvalidOperationException($"The simulated MXO 4 knows no command \"{sent}\"");
        }

        this.State[header + "?"] = Short(value);
    }

    protected override string Answer(string sent)
    {
        string query = sent.TrimStart(':');

        switch (query)
        {
            case "*OPC?":
                this.Now += TimeSpan.FromMilliseconds(5);
                return "1";

            case "SYSTem:ERRor?":
                return "0,\"No error\"";

            case "STATus:OPERation:CONDition?":
                return this.Condition().ToString(CultureInfo.InvariantCulture);

            case "ACQuire:SRATe?":
                return (this.Record / (10 * this.TimeDiv)).ToString("0.#########E+000", CultureInfo.InvariantCulture);

            // As the manual's example prints one: "-1E-07,9.980000000000001E-08,1000,1".
            case "CHANnel1:DATA:HEADer?":
                long points = this.Record;
                double first = NumberOf(this.State["TIMebase:HORizontal:POSition?"]) - (5 * this.TimeDiv);
                double last = first + ((points - 1) * (10 * this.TimeDiv / points));
                return $"{first.ToString("R", CultureInfo.InvariantCulture)},{last.ToString("R", CultureInfo.InvariantCulture)},{points},1";

            default:
                return this.State.TryGetValue(query, out string? answer)
                    ? answer
                    : throw new InvalidOperationException($"The simulated MXO 4 knows no question \"{sent}\"");
        }
    }

    protected override byte[] Block(string sent)
    {
        (string header, string value) = Split(sent.TrimStart(':'));

        if (header is not ("CHANnel1:DATA:VALues?" or "CHANnel1:DATA?"))
        {
            throw new InvalidOperationException($"The simulated MXO 4 sends no block for \"{sent}\"");
        }

        if (this.State["FORMat:DATA?"] != "REAL,32" || this.State["FORMat:BORDer?"] != "LSBF")
        {
            throw new InvalidOperationException($"The simulated MXO 4 sends its points as {this.State["FORMat:DATA?"]} - not as volts in a block");
        }

        // "If you send only one parameter, it is interpreted as offset"; "n + m <= record length".
        long[] numbers = value.Length == 0 ? [] : [.. value.Split(',').Select(part => long.Parse(part, CultureInfo.InvariantCulture))];
        long skip = numbers.Length > 0 ? numbers[0] : 0;
        long count = numbers.Length > 1 ? numbers[1] : this.Record - skip;

        if (skip < 0 || count < 0 || skip + count > this.Record)
        {
            throw new InvalidOperationException($"The simulated MXO 4 has no points {skip} to {skip + count} in a record of {this.Record}");
        }

        var data = new byte[count * 4];
        for (int i = 0; i < count; i++)
        {
            BinaryPrimitives.WriteSingleLittleEndian(data.AsSpan(i * 4, 4), (float)(IsHigh(skip + i) ? HighVolts : LowVolts));
        }

        this.Now += TimeSpan.FromSeconds(data.Length / 4_000_000.0);
        return BlockOf(data, data.Length.ToString(CultureInfo.InvariantCulture).Length);
    }

    // One look at the operation register: measuring (16), waiting for the trigger too (48), triggered too (112), ended (96).
    private int Condition()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return this.Running ? (this.NeverTriggers ? 48 : 112) : 0;
        }

        int look = this.thisLooksSinceSingle;

        if (look == 0)
        {
            this.thisLooksSinceSingle = 1;
            return 16;
        }

        if (look == 1 || (this.NeverTriggers && !this.thisForced && this.State["TRIGger:MODE?"] == "NORM"))
        {
            this.thisLooksSinceSingle = 2;
            return 48;
        }

        this.thisLooksSinceSingle++;
        return look == 2 ? 112 : 96;
    }

    private long Record => long.Parse(this.State["ACQuire:POINts?"], CultureInfo.InvariantCulture);

    private double TimeDiv => NumberOf(this.State["TIMebase:SCALe?"]);
}
