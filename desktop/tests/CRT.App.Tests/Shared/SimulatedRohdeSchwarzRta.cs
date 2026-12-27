using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A ROHDE & SCHWARZ RTA4000 AS ITS USER MANUAL SAYS IT ANSWERS (v11) - typed from the manual, not from CRT's reading of it
// (RohdeSchwarzRtaFamily):
//
//   - "ACQuire:STATe?" answers RUN, STOP or COMP - a single acquisition RUN until it is done, then COMP - and the operation
//     register's condition has its bit 3 (8) set while it waits for a trigger; in the automatic trigger mode a single acquisition
//     triggers by itself, in the normal one it waits until "*TRG";
//   - "ACQuire:POINts <n>" sets the closest of its record lengths and turns the automatic record length OFF; it is 20,000 points
//     and automatic as found;
//   - its points come as "FORMat" says - ASCII as found, which CRT cannot read as a block - a byte each once it is "UINT,8", 0 to
//     255, the middle of the screen at 127.5 and 25 codes a division;
//   - "CHANnel1:DATA:POINts" chooses the screen's points (DEF) or the memory's (MAX) - changed only while STOPPED, DEF whatever was
//     chosen while it runs - and asked back answers how many points come;
//   - the whole choice comes in ONE answer; its scale is the header (first time, last time, points, values a point) and four
//     answers of their own;
//   - the middle of the screen shows the offset less the position times the scale: 3 V and 0.02 divisions are 2.98 V;
//   - 12 divisions across; 2 MB/s of its own clock.
// ###########################################################################################
internal sealed class SimulatedRohdeSchwarzRta : SimulatedScope
{
    public static readonly DeepMemoryProfile Profile =
        new(RohdeSchwarzRtaFamily.FamilyName, [100_000, 200_000, 500_000, 1_000_000], 12, 5e9, 1_000_000, 2_000_000);

    public static MainDocument.OscilloscopeRow Model => RohdeSchwarzRtaFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Rohde & Schwarz",
        SeriesOrModel = "RTA4000",
        WaveformReading = RohdeSchwarzRtaFamily.FamilyName,
        MemoryDepths = "100k,200k,500k,1M",
        FastestSampleRate = "5GSa/s",
        PointsPerRead = "1M",
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    private static readonly long[] RecordLengths =
    [
        5_000, 10_000, 20_000, 50_000, 100_000, 200_000, 500_000,
        1_000_000, 2_000_000, 5_000_000, 10_000_000, 20_000_000, 50_000_000, 100_000_000, 200_000_000,
    ];

    private const int ScreenPoints = 1200;

    public Dictionary<string, string> State { get; } = new()
    {
        ["TRIGger:A:MODE?"] = "AUTO",
        ["TRIGger:A:TYPE?"] = "EDGE",
        ["TRIGger:A:EDGE:SLOPe?"] = "POS",
        ["TRIGger:A:LEVel1?"] = "0.75",
        ["TRIGger:A:SOURce?"] = "CH1",
        ["TRIGger:A:WIDTh:POLarity?"] = "POS",
        ["TRIGger:A:WIDTh:RANGe?"] = "LONG",
        ["TRIGger:A:WIDTh:WIDTh?"] = "1E-06",
        ["TIMebase:SCALe?"] = "5E-06",
        ["TIMebase:POSition?"] = "0",
        ["CHANnel1:SCALe?"] = "1",
        ["CHANnel1:OFFSet?"] = "3",
        ["CHANnel1:POSition?"] = "0.02",
        ["CHANnel1:STATe?"] = "1",
        ["CHANnel1:COUPling?"] = "DCL",
        ["ACQuire:POINts:AUTomatic?"] = "1",
        ["ACQuire:POINts?"] = "20000",
        ["FORMat?"] = "ASC,0",
    };

    public bool Running { get; private set; } = true;

    // Which points "CHANnel1:DATA?" was last asked to send - it stays set, and applies only while stopped.
    public string PointsChosen { get; private set; } = "DEF";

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
            case "*TRG":
                this.thisForced = true;
                return;
        }

        (string header, string value) = Split(command);

        switch (header)
        {
            case "ACQuire:POINts":
                long asked = long.Parse(value, CultureInfo.InvariantCulture);
                this.State["ACQuire:POINts?"] = RecordLengths.MinBy(length => Math.Abs(length - asked)).ToString(CultureInfo.InvariantCulture);
                this.State["ACQuire:POINts:AUTomatic?"] = "0";
                return;

            case "ACQuire:POINts:AUTomatic":
                bool automatic = value is "ON" or "1";
                this.State["ACQuire:POINts:AUTomatic?"] = automatic ? "1" : "0";
                if (automatic)
                {
                    this.State["ACQuire:POINts?"] = "20000";
                }

                return;

            // "The sample range can only be changed in STOP mode."
            case "CHANnel1:DATA:POINts":
                if (this.IsStopped)
                {
                    this.PointsChosen = Short(value);
                }

                return;
        }

        if (value.Length == 0 || !this.State.ContainsKey(header + "?"))
        {
            throw new InvalidOperationException($"The simulated RTA4000 knows no command \"{sent}\"");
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

            case "ACQuire:STATe?":
                return this.StateNow();

            case "STATus:OPERation:CONDition?":
                return this.IsWaitingForTrigger ? "8" : "0";

            case "ACQuire:SRATe?":
                return Plain(this.Record / (12 * this.TimeDiv));

            case "CHANnel1:DATA:POINts?":
                return this.Points.ToString(CultureInfo.InvariantCulture);

            case "CHANnel1:DATA:HEADer?":
                return $"{Plain(this.FirstTime)},{Plain(this.FirstTime + ((this.Points - 1) * this.TimeStep))},{this.Points},1";

            case "CHANnel1:DATA:XORigin?":
                return Plain(this.FirstTime);

            case "CHANnel1:DATA:XINCrement?":
                return Plain(this.TimeStep);

            case "CHANnel1:DATA:YORigin?":
                return Plain(this.VoltsOfByte0);

            case "CHANnel1:DATA:YINCrement?":
                return Plain(this.VoltsACode);

            default:
                return this.State.TryGetValue(query, out string? answer)
                    ? answer
                    : throw new InvalidOperationException($"The simulated RTA4000 knows no question \"{sent}\"");
        }
    }

    protected override byte[] Block(string sent)
    {
        if (sent.TrimStart(':') != "CHANnel1:DATA?")
        {
            throw new InvalidOperationException($"The simulated RTA4000 sends no block for \"{sent}\"");
        }

        if (this.State["FORMat?"] != "UINT,8")
        {
            throw new InvalidOperationException($"The simulated RTA4000 sends its points as {this.State["FORMat?"]} - no block of bytes");
        }

        int points = this.Points;
        byte low = (byte)Math.Round((LowVolts - this.VoltsOfByte0) / this.VoltsACode);
        byte high = (byte)Math.Round((HighVolts - this.VoltsOfByte0) / this.VoltsACode);
        byte[] data = [.. Enumerable.Range(0, points).Select(i => IsHigh(i) ? high : low)];

        this.Now += TimeSpan.FromSeconds(points / 2_000_000.0);
        return BlockOf(data, points.ToString(CultureInfo.InvariantCulture).Length);
    }

    // One look at the acquisition's state: a single acquisition waits (unless the trigger mode is automatic), acquires, and is complete.
    private string StateNow()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return this.Running ? "RUN" : "STOP";
        }

        if (this.WaitsForATrigger)
        {
            return "RUN";
        }

        return this.thisLooksSinceSingle++ < 2 ? "RUN" : "COMP";
    }

    // In the normal mode a pin that never triggers waits until a trigger is forced.
    private bool WaitsForATrigger => this.NeverTriggers && !this.thisForced && this.State["TRIGger:A:MODE?"] == "NORM";

    private bool IsWaitingForTrigger => this.thisLooksSinceSingle < 0
        ? this.Running && this.NeverTriggers
        : this.WaitsForATrigger || this.thisLooksSinceSingle <= 1;

    private bool IsStopped => !this.Running && (this.thisLooksSinceSingle < 0 || this.thisLooksSinceSingle > 2);

    private long Record => long.Parse(this.State["ACQuire:POINts?"], CultureInfo.InvariantCulture);

    // "If the acquisition is running, DEF is always used automatically."
    private int Points => this.IsStopped && this.PointsChosen == "MAX" ? (int)this.Record : ScreenPoints;

    private double TimeDiv => NumberOf(this.State["TIMebase:SCALe?"]);

    private double TimeStep => 12 * this.TimeDiv / this.Points;

    private double FirstTime => NumberOf(this.State["TIMebase:POSition?"]) - (6 * this.TimeDiv);

    // 256 codes over 10.24 divisions.
    private double VoltsACode => NumberOf(this.State["CHANnel1:SCALe?"]) * 10.24 / 256;

    private double VoltsOfByte0 =>
        NumberOf(this.State["CHANnel1:OFFSet?"]) - (NumberOf(this.State["CHANnel1:POSition?"]) * NumberOf(this.State["CHANnel1:SCALe?"]))
        - (127.5 * this.VoltsACode);

    private static string Plain(double value) => value.ToString("0.#########E+000", CultureInfo.InvariantCulture);
}
