using System.Globalization;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A SIGLENT SDS1104X-E AS THE "DIGITAL OSCILLOSCOPES PROGRAMMING GUIDE" SAYS IT ANSWERS (PG01-E02D) - typed from the guide, not from
// CRT's reading of it (SiglentOlderFamily):
//
//   - every answer echoes its command's short name and writes its unit, "C1:VDIV 1.00E+00V", "SARA 1.00E+09Sa/s", "TRMD AUTO" -
//     as the older models write them with WritesScaledUnits, "SARA 1.00 GSa/s", "SANU 70kpts", "TRDL 0.00 ns";
//   - commands by their long name or their short one ("TRIG_MODE" or "TRMD"), several in a line with ";" between them;
//   - no "run": "TRMD AUTO" or "TRMD NORM" runs it, "TRMD SINGLE" arms one acquisition, "STOP" and "TRMD STOP" stop it; its state
//     is its screen's word, "SAST Trig'd";
//   - "TRSE?" answers the trigger in one line, "TRSE EDGE,SR,C1,HT,OFF" or "TRSE GLIT,SR,C1,HT,PL,HV,1.00E-03S", and takes the
//     pairs to be changed alone; the slope and the level are the trigger channel's, "C1:TRSL", "C1:TRLV";
//   - the memory depth is a word, {14K|140K|1.4M|14M} with one channel of a pair on, and only the most it takes: the record is the
//     screen's FOURTEEN divisions at up to 1 GSa/s;
//   - "C1:WF? DAT2" answers "C1:WF DAT2," and a block of the record's points - every SP-th from FP on, NP of them at most, by
//     "WFSU" - signed bytes, 25 codes a division: volts = code x (volts a division / 25) - offset;
//   - there is no scale to ask for, and no waveform source, format or mode to set.
//
// As the SDS1000CML+ (IsCml): no "MSIZ" at all, EIGHTEEN divisions, and the reader's setup "currently only support NP" - it sends
// every point whatever SP says.
//
// AND WHAT THE PUBLISHED MODELS SEND TODAY THOUGH THE GUIDE DOES NOT HAVE IT - ":CHANNEL1:SCALE?" and ":CHANNEL1:SCALE", a
// "TRIG_LEVEL?" with no channel before it, "*CLS" and ":SYST:ERR?" - taken as the firmware of the scope they were typed on takes them.
// ###########################################################################################
internal sealed class SimulatedSiglentOlder : SimulatedScope
{
    public const double BytesPerSecond = 2_000_000;

    public static readonly DeepMemoryProfile Profile =
        new(SiglentOlderFamily.FamilyName, [14_000, 140_000, 1_400_000], 14, 1e9, 250_000, BytesPerSecond);

    public static MainDocument.OscilloscopeRow Model => SiglentOlderFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Siglent",
        SeriesOrModel = "SDS1000X-E",
        WaveformReading = SiglentOlderFamily.FamilyName,
        MemoryDepths = "14k,140k,1.4M",
        FastestSampleRate = "1GSa/s",
        PointsPerRead = "250k",
    });

    // An SDS1000CML+: no memory depth to read or set - what it holds is typed.
    public static MainDocument.OscilloscopeRow CmlModel => OscilloscopeModelRules.With(Model, copy =>
    {
        copy.SeriesOrModel = "SDS1000CML+";
        copy.QueryMemoryDepth = string.Empty;
        copy.SetMemoryDepth = string.Empty;
        copy.MemoryDepths = "20k,40k";
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    private static readonly string[] Depths = ["14K", "140K", "1.4M", "14M"];

    // The long names of the commands, by their short ones.
    private static readonly Dictionary<string, string> ShortNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["TRIG_MODE"] = "TRMD",
        ["SAMPLE_STATUS"] = "SAST",
        ["TRIG_SELECT"] = "TRSE",
        ["TRIG_SLOPE"] = "TRSL",
        ["TRIG_LEVEL"] = "TRLV",
        ["TIME_DIV"] = "TDIV",
        ["VOLT_DIV"] = "VDIV",
        ["OFFSET"] = "OFST",
        ["TRACE"] = "TRA",
        ["COUPLING"] = "CPL",
        ["MEMORY_SIZE"] = "MSIZ",
        ["SAMPLE_RATE"] = "SARA",
        ["SAMPLE_NUM"] = "SANU",
        ["TRIG_DELAY"] = "TRDL",
        ["WAVEFORM_SETUP"] = "WFSU",
        ["WAVEFORM"] = "WF",
        ["CYMOMETER"] = "CYMT",
        ["FORCE_TRIGGER"] = "FRTR",
        ["ARM_ACQUISITION"] = "ARM",
    };

    // The model with no memory depth command, eighteen divisions, and a reader that sends every point.
    public bool IsCml { get; init; }

    // Units as the SDS1000X, SDS1000X+ and SDS2000X write them: "1.00 GSa/s", "70kpts", "0.00 ns".
    public bool WritesScaledUnits { get; init; }

    public bool Running { get; private set; } = true;

    public string Mode { get; private set; } = "AUTO";

    public string TriggerKind { get; private set; } = "EDGE";

    public string TriggerSource { get; private set; } = "C1";

    public string PulseKind { get; private set; } = "P2";

    public double PulseSeconds { get; private set; } = 1e-3;

    public string Slope { get; private set; } = "POS";

    public double Level { get; private set; } = 0.75;

    public double TimeDiv { get; private set; } = 5e-6;

    public double VoltsDiv { get; private set; } = 1;

    public double Offset { get; private set; } = -3;

    public double Delay { get; private set; }

    public string Depth { get; private set; } = "14M";

    // As after power-on: "SP is set to 0, NP is set to 0, and FP is set to 0".
    public (long Every, long AtMost, long From) Setup { get; private set; }

    private int thisLooksSinceSingle = -1;
    private bool thisForced;

    private int Divisions => this.IsCml ? 18 : 14;

    // What the depth allows, at up to 1 GSa/s over the screen's divisions - the SDS1000CML+'s 40,000 points at its fastest.
    public long Record => this.IsCml
        ? (long)Math.Min(40_000, Math.Round(1e9 * this.Divisions * this.TimeDiv))
        : (long)Math.Min(DepthPoints(this.Depth), Math.Round(1e9 * this.Divisions * this.TimeDiv));

    public double SampleRate => this.Record / (this.Divisions * this.TimeDiv);

    // Everything a put-back has to bring back, in one line.
    public string Settings =>
        $"{this.Mode} {this.TriggerKind} {this.TriggerSource} {this.PulseKind} {this.PulseSeconds:R} {this.Slope} {this.Level:R} {this.TimeDiv:R} " +
        $"{this.VoltsDiv:R} {this.Offset:R} {this.Depth} SP,{this.Setup.Every},NP,{this.Setup.AtMost},FP,{this.Setup.From} {(this.Running ? "running" : "stopped")}";

    protected override void Take(string sent)
    {
        foreach (string command in sent.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            this.TakeOne(command);
        }
    }

    private void TakeOne(string sent)
    {
        (string header, string value) = Split(sent);

        // What the published models send, and the guide does not have.
        if (header.Equals("*CLS", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        if (header.Equals(":CHANNEL1:SCALE", StringComparison.OrdinalIgnoreCase))
        {
            this.VoltsDiv = Volts(value);
            return;
        }

        switch (ShortOf(header))
        {
            case "STOP":
                this.Stop();
                return;

            case "ARM":
                this.Arm();
                return;

            case "FRTR":
                this.thisForced = true;
                return;

            case "TRMD":
                this.SetMode(value);
                return;

            case "TRSE":
                this.SetTrigger(value);
                return;

            case "C1:TRSL":
                this.Slope = value.ToUpperInvariant() is "POS" or "NEG" or "WINDOW"
                    ? value.ToUpperInvariant()
                    : throw new InvalidOperationException($"The simulated Siglent knows no slope \"{value}\"");
                return;

            case "C1:TRLV":
                this.Level = Volts(value);
                return;

            case "TDIV":
                this.TimeDiv = Seconds(value);
                return;

            case "C1:VDIV":
                this.VoltsDiv = Volts(value);
                return;

            case "C1:OFST":
                this.Offset = Volts(value);
                return;

            case "MSIZ" when !this.IsCml:
                this.Depth = Depths.FirstOrDefault(word => string.Equals(word, value, StringComparison.OrdinalIgnoreCase)) ?? this.Depth;
                return;

            case "WFSU":
                this.SetSetup(value);
                return;

            default:
                throw new InvalidOperationException($"The simulated Siglent knows no command \"{sent}\"");
        }
    }

    private void Stop()
    {
        this.Running = false;
        this.Mode = "STOP";
        this.thisLooksSinceSingle = -1;
    }

    private void Arm()
    {
        this.Running = false;
        this.Mode = "SINGLE";
        this.thisLooksSinceSingle = 0;
        this.thisForced = false;
    }

    private void SetMode(string value)
    {
        switch (value.Trim().ToUpperInvariant())
        {
            case "AUTO":
            case "NORM":
                this.Mode = value.Trim().ToUpperInvariant();
                this.Running = true;
                this.thisLooksSinceSingle = -1;
                return;
            case "SINGLE":
                this.Arm();
                return;
            case "STOP":
                this.Stop();
                return;
            default:
                throw new InvalidOperationException($"The simulated Siglent knows no trigger mode \"{value}\"");
        }
    }

    // "TRSE <trig_type>,SR,<source>,HT,<hold_type>,HV,<hold_value1>" - "Pairs may be given in any order and restricted to those
    // variables to be changed."
    private void SetTrigger(string value)
    {
        string[] fields = [.. value.Split(',').Select(field => field.Trim())];

        this.TriggerKind = fields[0].ToUpperInvariant() is "EDGE" or "GLIT" or "SLEW" or "INTV" or "RUNT" or "DROP"
            ? fields[0].ToUpperInvariant()
            : throw new InvalidOperationException($"The simulated Siglent knows no trigger \"{fields[0]}\"");

        for (int i = 1; i + 1 < fields.Length; i += 2)
        {
            switch (fields[i].ToUpperInvariant())
            {
                case "SR":
                    this.TriggerSource = fields[i + 1].ToUpperInvariant();
                    break;
                case "HT" when this.TriggerKind == "GLIT":
                    this.PulseKind = fields[i + 1].ToUpperInvariant() is "PS" or "PL" or "P2" or "P1"
                        ? fields[i + 1].ToUpperInvariant()
                        : throw new InvalidOperationException($"The simulated Siglent knows no pulse \"{fields[i + 1]}\"");
                    break;
                case "HV" when this.TriggerKind == "GLIT":
                    this.PulseSeconds = Seconds(fields[i + 1]);
                    break;
                case "HT" or "HV" or "HV2":
                    break;
                default:
                    throw new InvalidOperationException($"The simulated Siglent knows no \"{fields[i]}\" in \"{value}\"");
            }
        }
    }

    // "You can set the sparse point or number of points or the first point using key-value pairs alone."
    private void SetSetup(string value)
    {
        string[] fields = [.. value.Split(',').Select(field => field.Trim())];
        (long every, long atMost, long from) = this.Setup;

        for (int i = 0; i + 1 < fields.Length; i += 2)
        {
            long number = long.Parse(fields[i + 1], CultureInfo.InvariantCulture);

            switch (fields[i].ToUpperInvariant())
            {
                case "SP":
                    every = number;
                    break;
                case "NP":
                    atMost = number;
                    break;
                case "FP":
                    from = number;
                    break;
                default:
                    throw new InvalidOperationException($"The simulated Siglent knows no \"{fields[i]}\" in \"{value}\"");
            }
        }

        this.Setup = (every, atMost, from);
    }

    protected override string Answer(string sent)
    {
        string query = sent.Trim();

        if (query.Contains(';', StringComparison.Ordinal))
        {
            throw new InvalidOperationException($"The simulated Siglent is asked one question a line, not \"{sent}\"");
        }

        switch (query.ToUpperInvariant())
        {
            case "*OPC?":
                this.Now += TimeSpan.FromMilliseconds(5);
                return "*OPC 1";
            case "*IDN?":
                return this.IsCml ? "*IDN SIGLENT,SDS1102CML+,SDS00002110025,3.01.01.22" : "Siglent Technologies,SDS1104X-E,SDS1EBAC0L0098,7.6.1.15";
            case ":SYST:ERR?":
                return "0";

            // The newer spelling the published models ask the volts a division by: no header, no unit.
            case ":CHANNEL1:SCALE?":
                return ThreeDigits(this.VoltsDiv);
        }

        (string header, string value) = Split(query);

        switch (ShortOf(header))
        {
            case "SAST?":
                return "SAST " + this.Status();
            case "TRMD?":
                return "TRMD " + this.Mode;
            case "TRSE?":
                return this.TriggerKind == "GLIT"
                    ? $"TRSE GLIT,SR,{this.TriggerSource},HT,{this.PulseKind},HV,{ThreeDigits(this.PulseSeconds)}S"
                    : $"TRSE {this.TriggerKind},SR,{this.TriggerSource},HT,OFF";
            case "C1:TRSL?":
                return "C1:TRSL " + this.Slope;

            // "The TRIG_LEVEL? query returns the trigger level of the current trigger source" - asked with its channel or, as the
            // published models do, without.
            case "C1:TRLV?" or "TRLV?":
                return $"C1:TRLV {ThreeDigits(this.Level)}V";
            case "TDIV?":
                return $"TDIV {ThreeDigits(this.TimeDiv)}S";
            case "C1:VDIV?":
                return $"C1:VDIV {ThreeDigits(this.VoltsDiv)}V";
            case "C1:OFST?":
                return $"C1:OFST {ThreeDigits(this.Offset)}V";
            case "C1:TRA?":
                return "C1:TRA ON";
            case "C1:CPL?":
                return "C1:CPL D1M";
            case "MSIZ?" when !this.IsCml:
                return "MSIZ " + this.Depth;
            case "SARA?":
                return this.IsCml ? $"SARA  {Plain(this.SampleRate / 1e3, "0.0")}kSa"
                    : this.WritesScaledUnits ? $"SARA {Plain(this.SampleRate / 1e9, "0.00")} GSa/s"
                    : $"SARA {ThreeDigits(this.SampleRate)}Sa/s";
            case "SANU?" when value.Equals("C1", StringComparison.OrdinalIgnoreCase):
                return this.IsCml ? $"SANU  {this.Record.ToString(CultureInfo.InvariantCulture)}"
                    : this.WritesScaledUnits ? $"SANU {Plain(this.Record / 1e3, "0.##")}kpts"
                    : $"SANU {ThreeDigits(this.Record)}pts";
            case "TRDL?":
                return this.WritesScaledUnits ? $"TRDL {Plain(this.Delay * 1e9, "0.00")} ns" : $"TRDL {ThreeDigits(this.Delay)}s";
            case "WFSU?":
                return $"WFSU SP,{this.Setup.Every},NP,{this.Setup.AtMost},FP,{this.Setup.From}";
            case "CYMT?":
                return "CYMT 1.00E+07Hz";
            default:
                throw new InvalidOperationException($"The simulated Siglent knows no question \"{sent}\"");
        }
    }

    protected override byte[] Block(string sent)
    {
        (string header, string value) = Split(sent.Trim());

        if (ShortOf(header) != "C1:WF?" || !value.Equals("DAT2", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException($"The simulated Siglent sends no block for \"{sent}\"");
        }

        // "SP = 0 sends all data points. SP = 1 sends all data points." - and "currently only support NP" on the SDS1000CML+.
        long every = this.IsCml ? 1 : Math.Max(1, this.Setup.Every);
        long from = this.IsCml ? 0 : this.Setup.From;
        long there = Math.Max(0, (this.Record - from + every - 1) / every);
        long count = this.Setup.AtMost > 0 ? Math.Min(this.Setup.AtMost, there) : there;
        var data = new byte[count];

        for (long i = 0; i < count; i++)
        {
            double volts = IsHigh(from + (i * every)) ? HighVolts : LowVolts;
            data[i] = unchecked((byte)(sbyte)Math.Clamp(Math.Round((volts + this.Offset) * 25 / this.VoltsDiv), -128, 127));
        }

        this.Now += TimeSpan.FromSeconds(data.Length / BytesPerSecond);

        // "The head of message: C1:WF DAT2. These are followed by the string #9000000070" - the connection passes over the head
        // (ScopeScpiClient) and hands over the block.
        return BlockOf(data, 9);
    }

    private string Status()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return !this.Running ? "Stop"
                : !this.NeverTriggers ? "Trig'd"
                : this.Mode == "AUTO" ? "Auto" : "Ready";
        }

        int look = this.thisLooksSinceSingle;

        if (look == 0)
        {
            this.thisLooksSinceSingle = 1;
            return "Arm";
        }

        if (look == 1 || (this.NeverTriggers && !this.thisForced))
        {
            this.thisLooksSinceSingle = 2;
            return "Ready";
        }

        this.thisLooksSinceSingle++;
        return look == 2 ? "Trig'd" : "Stop";
    }

    // A command's header by its short names, a channel before it kept: "C1:TRIG_LEVEL?" is "C1:TRLV?".
    private static string ShortOf(string header)
    {
        bool asks = header.EndsWith('?');
        string name = asks ? header[..^1] : header;
        int colon = name.IndexOf(':', StringComparison.Ordinal);
        string channel = colon > 0 ? name[..(colon + 1)].ToUpperInvariant() : string.Empty;
        string word = colon > 0 ? name[(colon + 1)..] : name;

        return channel + (ShortNames.TryGetValue(word, out string? shortName) ? shortName : word.ToUpperInvariant()) + (asks ? "?" : string.Empty);
    }

    private static double DepthPoints(string word) => NumberOf(word[..^1]) * (word[^1] is 'K' ? 1e3 : 1e6);

    // "If there is no unit (V/mV/uV) added, it defaults to volts (V)."
    private static double Volts(string value) => WithUnit(value, "V");

    // "If there is no unit (S/mS/uS/nS) added, it defaults to be S."
    private static double Seconds(string value) => WithUnit(value, "S");

    private static double WithUnit(string value, string unit)
    {
        string text = value.Trim();

        if (text.EndsWith(unit, StringComparison.OrdinalIgnoreCase))
        {
            text = text[..^1];
        }

        double by = text.Length > 0
            ? char.ToUpperInvariant(text[^1]) switch { 'M' => 1e-3, 'U' => 1e-6, 'N' => 1e-9, _ => 1 }
            : 1;

        return NumberOf(by == 1 ? text : text[..^1]) * by;
    }

    private static string ThreeDigits(double value) => Plain(value, "0.00E+00");

    // A number with a point for its decimals, whatever language the computer is set to.
    private static string Plain(double value, string format) => value.ToString(format, CultureInfo.InvariantCulture);
}
