using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A RIGOL DHO AS ITS PROGRAMMING GUIDE SAYS IT ANSWERS (DHO800/DHO900 PGA39106-1110) - AND, WHERE THE GUIDE SAYS NOTHING, AS OTHERS
// MEASURED A DHO814 TO (firmware 00.01.05) - typed in from there, not from CRT's reading of it (RigolDhoFamily):
//
//   - the memory depth is set by a word of its list - "1k", "1000" or "1e3", and so on, or "AUTO" - and answered "in scientific
//     notation" ("1.0000E+05"), a spelling it does NOT take back; on AUTO it answers the depth it picked (measured both);
//   - the scale's points are the read range's, STARt to STOP, in the memory's mode (measured) - the screen's are 1,000 - and a range
//     past what the mode has is not taken: 1 to 1,000 in NORMal, 1 to the depth in RAW;
//   - the memory is read only while it is stopped; 25 codes a division, unsigned;
//   - ":TRIGger:STATus?" is one of TD, WAIT, RUN, AUTO, STOP; "*OPC?" answers 0 (measured), which CRT only logs;
//   - it has 1.25 GSa/s at most and 10 divisions across.
//
// Commands are understood in their long or short form, capitals aside (SimulatedScope.Names).
// ###########################################################################################
internal sealed class SimulatedRigolDho : SimulatedScope
{
    public const double BytesPerSecond = 2_000_000;

    private const double FastestRate = 1.25e9;

    private const int ScreenPoints = 1_000;

    // 0 V three divisions of 25 codes under the middle, whose code is 128.
    private const double VoltsPerCode = 0.04;

    public static readonly DeepMemoryProfile Profile =
        new(RigolDhoFamily.FamilyName, [1_000, 10_000, 100_000, 1_000_000], 10, FastestRate, 100_000, BytesPerSecond);

    public static MainDocument.OscilloscopeRow Model => RigolDhoFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Rigol",
        SeriesOrModel = "DHO800",
        WaveformReading = RigolDhoFamily.FamilyName,
        MemoryDepths = "1k,10k,100k,1M",
        FastestSampleRate = "1.25GSa/s",
        PointsPerRead = "100k",
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    // The depths it takes, each in the guide's three spellings.
    private static readonly Dictionary<string, long> DepthWords = new(StringComparer.OrdinalIgnoreCase)
    {
        ["1k"] = 1_000, ["1000"] = 1_000, ["1e3"] = 1_000,
        ["10k"] = 10_000, ["10000"] = 10_000, ["1e4"] = 10_000,
        ["100k"] = 100_000, ["100000"] = 100_000, ["1e5"] = 100_000,
        ["1M"] = 1_000_000, ["1000000"] = 1_000_000, ["1e6"] = 1_000_000,
        ["5M"] = 5_000_000, ["5000000"] = 5_000_000, ["5e6"] = 5_000_000,
        ["10M"] = 10_000_000, ["10000000"] = 10_000_000, ["1e7"] = 10_000_000,
        ["25M"] = 25_000_000, ["25000000"] = 25_000_000, ["2.5e7"] = 25_000_000,
    };

    // Every setting with a question of its own, by the guide's spelling: what it answers now.
    public Dictionary<string, string> State { get; } = new()
    {
        [":TRIGger:SWEep?"] = "AUTO",
        [":TRIGger:MODE?"] = "EDGE",
        [":TRIGger:EDGE:SOURce?"] = "CHAN1",
        [":TRIGger:EDGE:LEVel?"] = "7.500000E-01",
        [":TRIGger:EDGE:SLOPe?"] = "POS",
        [":TIMebase:SCALe?"] = "5.000000E-06",
        [":TIMebase:MAIN:OFFSet?"] = "0.000000E+00",
        [":CHANnel1:DISPlay?"] = "1",
        [":CHANnel1:SCALe?"] = "1.000000E+00",
        [":CHANnel1:OFFSet?"] = "-3.000000E+00",
        [":CHANnel1:COUPling?"] = "DC",
        [":WAVeform:SOURce?"] = "CHAN2",
        [":WAVeform:MODE?"] = "NORM",
        [":WAVeform:FORMat?"] = "WORD",
        [":WAVeform:STARt?"] = "1",
        [":WAVeform:STOP?"] = "1000",
        [":MEASure:COUNter:SOURce?"] = "CHAN1",
        [":MEASure:COUNter:VALue?"] = "0.000000E+00",
    };

    // The depth it is set to - null on AUTO.
    public long? DepthSet { get; set; } = 10_000;

    // The depths its own series has - the guides' lists differ: the MHO900's has no 5M. One no guide lists is set by its digits alone.
    public IReadOnlyList<long> Depths { get; init; } = [1_000, 10_000, 100_000, 1_000_000, 5_000_000, 10_000_000, 25_000_000];

    public bool Running { get; private set; } = true;

    private int thisLooksSinceSingle = -1;
    private bool thisForced;

    // The depth it has: the one set, or on AUTO what its fastest rate makes of the screen's ten divisions.
    public long Depth => this.DepthSet ?? (long)Math.Round(FastestRate * 10 * this.TimeDiv);

    private double TimeDiv => NumberOf(this.State[":TIMebase:SCALe?"]);

    private double SampleRate => Math.Min(FastestRate, this.Depth / (10 * this.TimeDiv));

    private bool IsRaw => this.State[":WAVeform:MODE?"] == "RAW";

    private long Start => long.Parse(this.State[":WAVeform:STARt?"], CultureInfo.InvariantCulture);

    private long Stop => long.Parse(this.State[":WAVeform:STOP?"], CultureInfo.InvariantCulture);

    protected override void Take(string command)
    {
        (string header, string value) = Split(command.Trim());

        if (Names(":RUN", header))
        {
            this.Running = true;
            this.thisLooksSinceSingle = -1;
        }
        else if (Names(":STOP", header))
        {
            this.Running = false;
            this.thisLooksSinceSingle = -1;
        }
        else if (Names(":SINGle", header))
        {
            this.Running = false;
            this.thisLooksSinceSingle = 0;
            this.thisForced = false;
        }
        else if (Names(":TFORce", header))
        {
            this.thisForced = true;
        }
        else if (Names(":ACQuire:MDEPth", header))
        {
            this.SetDepth(value);
        }
        else if (InGuideSpelling(this.State.Keys, header + "?") is not { } setting || value.Length == 0)
        {
            throw new InvalidOperationException($"The simulated DHO knows no command \"{command}\"");
        }
        else if (setting is ":WAVeform:STARt?" or ":WAVeform:STOP?")
        {
            long point = long.Parse(value, CultureInfo.InvariantCulture);

            if (point >= 1 && point <= (this.IsRaw ? this.Depth : ScreenPoints))
            {
                this.State[setting] = value;
            }
        }
        else
        {
            this.State[setting] = Short(value);
        }
    }

    // One of its list's spellings, or AUTO - anything else, its own answer too, is not taken.
    private void SetDepth(string value)
    {
        if (string.Equals(value, "AUTO", StringComparison.OrdinalIgnoreCase))
        {
            this.DepthSet = null;
        }
        else if ((DepthWords.TryGetValue(value, out long depth) || long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out depth))
                 && this.Depths.Contains(depth))
        {
            this.DepthSet = depth;
        }
    }

    protected override string Answer(string query)
    {
        string text = query.Trim();

        if (Names("*OPC?", text))
        {
            this.Now += TimeSpan.FromMilliseconds(5);
            return "0";
        }

        if (Names(":SYSTem:ERRor?", text))
        {
            return "0,\"No error\"";
        }

        if (Names(":TRIGger:STATus?", text))
        {
            return this.Status();
        }

        if (Names(":ACQuire:MDEPth?", text))
        {
            return this.Depth.ToString("0.0000E+00", CultureInfo.InvariantCulture);
        }

        if (Names(":ACQuire:SRATe?", text))
        {
            return this.SampleRate.ToString("0.000000E+0", CultureInfo.InvariantCulture);
        }

        if (Names(":WAVeform:PREamble?", text))
        {
            return this.Preamble();
        }

        return InGuideSpelling(this.State.Keys, text) is { } setting
            ? this.State[setting]
            : throw new InvalidOperationException($"The simulated DHO knows no question \"{query}\"");
    }

    // "<format>,<type>,<points>,<count>,<xincrement>,<xorigin>,<xreference>,<yincrement>,<yorigin>,<yreference>".
    private string Preamble()
    {
        double step = this.IsRaw ? 1 / this.SampleRate : 10 * this.TimeDiv / ScreenPoints;
        long points = this.IsRaw ? this.Stop - this.Start + 1 : ScreenPoints;
        double first = this.IsRaw ? (this.Start - 1 - (this.Depth / 2.0)) * step : -5 * this.TimeDiv;

        return string.Create(
            CultureInfo.InvariantCulture,
            $"0,{(this.IsRaw ? 2 : 0)},{points},1,{step:0.000000E+0},{first:0.000000E+0},0,{VoltsPerCode:0.000000E+0},-75,128");
    }

    protected override byte[] Block(string query)
    {
        if (!Names(":WAVeform:DATA?", query.Trim()))
        {
            throw new InvalidOperationException($"The simulated DHO sends no block for \"{query}\"");
        }

        if (this.State[":WAVeform:SOURce?"] != "CHAN1" || this.State[":WAVeform:FORMat?"] != "BYTE")
        {
            throw new InvalidOperationException("The simulated DHO's waveform reader is not at channel 1's bytes");
        }

        if (this.IsRaw && this.Running)
        {
            throw new InvalidOperationException("The simulated DHO's memory is read only while it is stopped");
        }

        long from = this.IsRaw ? this.Start - 1 : 0;
        long count = this.IsRaw ? this.Stop - this.Start + 1 : ScreenPoints;
        var data = new byte[count];

        for (long i = 0; i < count; i++)
        {
            data[i] = (byte)Math.Round(((IsHigh(from + i) ? HighVolts : LowVolts) / VoltsPerCode) - 75 + 128);
        }

        this.Now += TimeSpan.FromSeconds(count / BytesPerSecond);
        return BlockOf(data, 9);
    }

    // One look at its state: armed, triggered, stopped after a single; by its sweep while it runs.
    private string Status()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return !this.Running ? "STOP" : !this.NeverTriggers ? "TD" : this.State[":TRIGger:SWEep?"] == "AUTO" ? "AUTO" : "WAIT";
        }

        int look = this.thisLooksSinceSingle;

        if (look == 0 || (this.NeverTriggers && !this.thisForced))
        {
            this.thisLooksSinceSingle = 1;
            return "WAIT";
        }

        this.thisLooksSinceSingle++;
        return look == 1 ? "TD" : "STOP";
    }
}
