using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A SIGLENT SDS2000X PLUS AS THE "SDS SERIES DIGITAL OSCILLOSCOPE PROGRAMMING GUIDE" SAYS IT ANSWERS (EN11H) - typed from the guide,
// not from CRT's reading of it (SiglentFamily):
//
//   - its acquisition state is a word of its screen: "Arm", "Ready", "Trig'd", "Stop" after ":TRIGger:MODE SINGle", "Auto" or
//     "Trig'd" while it runs; a single acquisition IS a trigger mode, as a forced one is (FTRIG), and setting AUTO or NORMal makes
//     it run;
//   - the memory depth is a word of its own list - {20k|200k|2M|20M|200M} with one channel on - and only the MOST it takes: the
//     record is the screen's ten divisions at up to 2 GSa/s. Set only while it runs (a community driver's finding, not the guide's);
//   - ":WAVeform:PREamble?" answers "#9000000346" and the 346 bytes of the descriptor, least significant byte first;
//   - ":WAVeform:DATA?" answers the record's points of the waveform source from ":WAVeform:STARt" on, every ":WAVeform:INTerval"-th,
//     at most ":WAVeform:POINt" of them (0, as found here, for all) - signed bytes with 0 in the middle of the screen, 30 codes a
//     division - and "when ... the ADC bit is more than 8bit, it must to use the command to set to WORD before transferring waveform
//     data": two bytes a point then, "left aligned, and the lower bit is zero filled" (AdcBits; one of 8 bits takes both widths), in
//     the order ":WAVeform:BYTeorder" says, the low one first as found;
//   - the length a block of words announces is its bytes' - or its points' (AnnouncesPoints: "the number of the waveform data
//     points", p1036, as a community driver measured the SDS7000A and a few firmwares of two other series to);
//   - ":TRIGger:RUN" "sets the oscilloscope to run" (p733) in the trigger mode it has: after a single acquisition, for one more -
//     taken so as the guide does not say otherwise, and a scope that stopped by itself is still in its single mode;
//   - the descriptor's count is the record's (CountsThinnedPoints: of the points sent - the guide does not say which);
//   - numbers come with three digits ("5.00E-06");
//   - ":TRIGger:PULSe:TLOWer" "is not valid when the limit range type is LESSthan", TUPPer not when it is GREATerthan;
//   - volts = code x (volts a division / 30) - offset: with an offset of -3 V the middle of the screen is 3 V.
//
// AND WHAT THE SIGLENT MODELS OF CRT 4.0 SEND THOUGH THIS GUIDE DOES NOT HAVE IT - the older series' "STOP", "TRIG_MODE
// SINGLE|AUTO|NORM|STOP", "*CLS" and ":SYST:ERR?" - taken as the firmware takes them, as a community driver sends them to these
// very models, unless TakesOnlyItsGuides. Commands are understood in their long or short form, capitals aside, as a scope does
// (SimulatedScope.Names).
// ###########################################################################################
internal sealed class SimulatedSiglent : SimulatedScope
{
    public const double BytesPerSecond = 5_000_000;

    public static readonly DeepMemoryProfile Profile = new(SiglentFamily.FamilyName, [20_000, 200_000, 2_000_000], 10, 2e9, 50_000, BytesPerSecond);

    // Read a byte a point, as a model of 8 bits may be - the family's own is by words.
    public static MainDocument.OscilloscopeRow Model => SiglentFamily.Instance.Filled(new MainDocument.OscilloscopeRow
    {
        Brand = "Siglent",
        SeriesOrModel = "SDS2000X Plus",
        WaveformReading = SiglentFamily.FamilyName,
        MemoryDepths = "20k,200k,2M",
        FastestSampleRate = "2GSa/s",
        PointsPerRead = "50k",
        WaveformAsBytes = ":WAVeform:WIDTh BYTE",
    });

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    // The depths it takes with one channel on - the SDS2000X Plus's, unless a test gives it another model's.
    public IReadOnlyList<string> DepthWords { get; init; } = ["20k", "200k", "2M", "20M", "200M"];

    // Every setting with a question of its own, by the guide's spelling: what it answers now.
    public Dictionary<string, string> State { get; } = new()
    {
        [":TRIGger:MODE?"] = "AUTO",
        [":TRIGger:TYPE?"] = "EDGE",
        [":TRIGger:EDGE:SLOPe?"] = "RISing",
        [":TRIGger:EDGE:LEVel?"] = "7.50E-01",
        [":TRIGger:EDGE:SOURce?"] = "C1",
        [":TRIGger:PULSe:POLarity?"] = "POSitive",
        [":TRIGger:PULSe:LIMit?"] = "INNer",
        [":TRIGger:PULSe:TLOWer?"] = "1.00E-06",
        [":TRIGger:PULSe:TUPPer?"] = "2.00E-06",
        [":TRIGger:PULSe:LEVel?"] = "7.50E-01",
        [":TRIGger:PULSe:SOURce?"] = "C1",
        [":TIMebase:SCALe?"] = "5.00E-06",
        [":TIMebase:DELay?"] = "0.00E+00",
        [":CHANnel1:SCALe?"] = "1.00E+00",
        [":CHANnel1:OFFSet?"] = "-3.00E+00",
        [":CHANnel1:SWITch?"] = "ON",
        [":CHANnel1:COUPling?"] = "DC",
        [":ACQuire:MDEPth?"] = "20M",
        [":WAVeform:SOURce?"] = "C2",
        [":WAVeform:STARt?"] = "0",
        [":WAVeform:INTerval?"] = "1",
        [":WAVeform:POINt?"] = "0",
        [":WAVeform:WIDTh?"] = "BYTE",
        [":WAVeform:BYTeorder?"] = "LSB",
    };

    // The words a setting takes, by the guide's spelling - a setting not here takes a number.
    private static readonly Dictionary<string, string[]> Words = new()
    {
        [":TRIGger:TYPE?"] = ["EDGE", "PULSE", "SLOPe", "INTerval", "RUNT", "WINDow", "DROPout", "VIDeo"],
        [":TRIGger:EDGE:SLOPe?"] = ["RISing", "FALLing", "ALTernate"],
        [":TRIGger:EDGE:SOURce?"] = ["C1", "C2", "C3", "C4", "EX", "EX5", "LINE"],
        [":TRIGger:PULSe:POLarity?"] = ["POSitive", "NEGative"],
        [":TRIGger:PULSe:LIMit?"] = ["LESSthan", "GREATerthan", "INNer", "OUTer"],
        [":TRIGger:PULSe:SOURce?"] = ["C1", "C2", "C3", "C4"],
        [":CHANnel1:SWITch?"] = ["ON", "OFF"],
        [":CHANnel1:COUPling?"] = ["DC", "AC", "GND"],
        [":WAVeform:SOURce?"] = ["C1", "C2", "C3", "C4"],
        [":WAVeform:WIDTh?"] = ["BYTE", "WORD"],
        [":WAVeform:BYTeorder?"] = ["LSB", "MSB"],
    };

    // Whole numbers, answered as they were set.
    private static readonly string[] Counts = [":WAVeform:STARt?", ":WAVeform:INTerval?", ":WAVeform:POINt?"];

    public bool Running { get; private set; } = true;

    // The probe's factor: the channel's scale and offset are answered with it, the descriptor's without.
    public double Probe { get; init; } = 1;

    // Whether the descriptor counts the points SENT - the record's every interval-th - where it otherwise counts the record's.
    public bool CountsThinnedPoints { get; init; }

    // The codes a division its descriptor says: 30, or - a 12-bit model's - of a wider code than the byte sent.
    public double DescriptorCodesPerDivision { get; init; } = 30;

    // What stands after them: nothing said, or - the first firmware - its smallest code, the largest standing in their place.
    public double DescriptorAfterCodesPerDivision { get; init; }

    // The codes a division of the byte at a point's top: 30, and down to 4 on the SDS6000 family.
    public double ByteCodesPerDivision { get; init; } = 30;

    // Whether the length a block of words announces counts its points.
    public bool AnnouncesPoints { get; init; }

    // How many bits its converter has: over 8, its points are sent as words alone.
    public int AdcBits { get; init; } = 8;

    // Whether the older series' commands, which its guide does not have, are none to it.
    public bool TakesOnlyItsGuides { get; init; }

    private int thisLooksSinceSingle = -1;
    private bool thisForced;

    protected override void Take(string sent)
    {
        (string header, string value) = Split(sent.Trim());

        // The older series' commands CRT 4.0's models still send.
        switch (this.TakesOnlyItsGuides ? string.Empty : header.ToUpperInvariant())
        {
            case "STOP":
                this.Stop();
                return;
            case "*CLS":
                return;
            case "TRIG_MODE" or "TRMD":
                this.SetMode(value);
                return;
        }

        if (Names(":TRIGger:RUN", header))
        {
            bool isSingle = this.State[":TRIGger:MODE?"] == "SINGle";
            this.Running = !isSingle;
            this.thisLooksSinceSingle = isSingle ? 0 : -1;
            this.thisForced = false;
            return;
        }

        if (Names(":TRIGger:STOP", header))
        {
            this.Stop();
            return;
        }

        if (Names(":TRIGger:MODE", header))
        {
            this.SetMode(value);
            return;
        }

        if (Names(":ACQuire:MDEPth", header))
        {
            // Only a word of its list, and only while it runs.
            if (this.Running && this.DepthWords.FirstOrDefault(word => string.Equals(word, value, StringComparison.OrdinalIgnoreCase)) is { } depth)
            {
                this.State[":ACQuire:MDEPth?"] = depth;
            }

            return;
        }

        if (InGuideSpelling(this.State.Keys, header + "?") is not { } setting || value.Length == 0)
        {
            throw new InvalidOperationException($"The simulated Siglent knows no command \"{sent}\"");
        }

        // "The command is not valid when the limit range type is LESSthan" - and the upper one not when it is GREATerthan.
        string limit = this.State[":TRIGger:PULSe:LIMit?"];
        if ((setting == ":TRIGger:PULSe:TLOWer?" && limit == "LESSthan") || (setting == ":TRIGger:PULSe:TUPPer?" && limit == "GREATerthan"))
        {
            return;
        }

        if (Words.TryGetValue(setting, out string[]? words))
        {
            this.State[setting] = words.FirstOrDefault(word => Names(word, value))
                ?? throw new InvalidOperationException($"The simulated Siglent takes no \"{value}\" for {setting.TrimEnd('?')}");
        }
        else if (Counts.Contains(setting))
        {
            long count = (long)NumberOf(value);
            this.State[setting] = (setting == ":WAVeform:INTerval?" ? Math.Max(1, count) : Math.Max(0, count)).ToString(CultureInfo.InvariantCulture);
        }
        else
        {
            this.State[setting] = ThreeDigits(NumberOf(value));
        }
    }

    private void Stop()
    {
        this.Running = false;
        this.thisLooksSinceSingle = -1;
    }

    // AUTO and NORMal make it run; SINGle arms one acquisition; FTRIG forces one; the older series' STOP stops it.
    private void SetMode(string value)
    {
        string word = value.Trim().ToUpperInvariant();

        if (word == "STOP")
        {
            this.Stop();
        }
        else if (word.StartsWith("SING", StringComparison.Ordinal))
        {
            this.State[":TRIGger:MODE?"] = "SINGle";
            this.Running = false;
            this.thisLooksSinceSingle = 0;
            this.thisForced = false;
        }
        else if (word == "FTRIG")
        {
            this.State[":TRIGger:MODE?"] = "FTRIG";
            this.thisForced = true;
        }
        else if (word is "AUTO" or "NORM" or "NORMAL")
        {
            this.State[":TRIGger:MODE?"] = word == "AUTO" ? "AUTO" : "NORMal";
            this.Running = true;
            this.thisLooksSinceSingle = -1;
        }
        else
        {
            throw new InvalidOperationException($"The simulated Siglent knows no trigger mode \"{value}\"");
        }
    }

    protected override string Answer(string sent)
    {
        string query = sent.Trim();

        switch (query.ToUpperInvariant())
        {
            case "*OPC?":
                this.Now += TimeSpan.FromMilliseconds(5);
                return "1";
            case "*IDN?":
                return "Siglent Technologies,SDS2104X Plus,SDS2PCBX0000000,1.5.2R1";
            case ":SYST:ERR?" or "SYST:ERR?":
                return "0";
        }

        if (Names(":TRIGger:STATus?", query))
        {
            return this.Status();
        }

        if (Names(":ACQuire:SRATe?", query))
        {
            return ThreeDigits(this.SampleRate);
        }

        if (Names(":ACQuire:POINts?", query))
        {
            return ThreeDigits(this.Record);
        }

        if (Names(":WAVeform:MAXPoint?", query))
        {
            return "10000000";
        }

        return InGuideSpelling(this.State.Keys, query) is { } setting
            ? this.State[setting]
            : throw new InvalidOperationException($"The simulated Siglent knows no question \"{sent}\"");
    }

    protected override byte[] Block(string sent)
    {
        string query = sent.Trim();

        if (Names(":WAVeform:PREamble?", query))
        {
            return BlockOf(this.Descriptor(), 9);
        }

        if (!Names(":WAVeform:DATA?", query))
        {
            throw new InvalidOperationException($"The simulated Siglent sends no block for \"{sent}\"");
        }

        if (this.State[":WAVeform:SOURce?"] != "C1")
        {
            throw new InvalidOperationException($"The simulated Siglent's waveform source is {this.State[":WAVeform:SOURce?"]} - not channel 1");
        }

        if (!this.SendsWords && this.AdcBits > 8)
        {
            throw new InvalidOperationException($"The simulated Siglent of {this.AdcBits} bits sends no points as {this.State[":WAVeform:WIDTh?"]}");
        }

        long start = this.Count(":WAVeform:STARt?");
        long interval = this.Count(":WAVeform:INTerval?");
        long count = this.SentPoints;
        var data = new byte[count * (this.SendsWords ? 2 : 1)];

        for (long i = 0; i < count; i++)
        {
            if (this.SendsWords && this.SendsHighByteFirst)
            {
                BinaryPrimitives.WriteInt16BigEndian(data.AsSpan((int)(i * 2)), this.WordOf(start + (i * interval)));
            }
            else if (this.SendsWords)
            {
                BinaryPrimitives.WriteInt16LittleEndian(data.AsSpan((int)(i * 2)), this.WordOf(start + (i * interval)));
            }
            else
            {
                data[i] = unchecked((byte)this.CodeOf(start + (i * interval)));
            }
        }

        this.Now += TimeSpan.FromSeconds(data.Length / BytesPerSecond);

        // "shows the number of digits according to the actual data length, instead of the fixed 9 digits" (EN11D and later).
        int announced = this.AnnouncesPoints && this.SendsWords ? (int)count : data.Length;
        return BlockOf(data, announced.ToString(CultureInfo.InvariantCulture).Length, announced);
    }

    private bool SendsWords => this.State[":WAVeform:WIDTh?"] == "WORD";

    private bool SendsHighByteFirst => this.State[":WAVeform:BYTeorder?"] == "MSB";

    // A point of the record as a signed code: volts = code x (volts a division / codes a division) - offset, both without the
    // probe's factor.
    private sbyte CodeOf(long index)
    {
        double volts = IsHigh(index) ? HighVolts : LowVolts;
        double code = (volts + this.Offset) * this.ByteCodesPerDivision / this.VoltsDivision;

        return (sbyte)Math.Clamp(Math.Round(code), -128, 127);
    }

    // The same point in the converter's own bits, moved up to the top of 16 and the bits under it zero.
    private short WordOf(long index)
    {
        double volts = IsHigh(index) ? HighVolts : LowVolts;
        double most = Math.Pow(2, this.AdcBits - 1);
        double code = (volts + this.Offset) * this.ByteCodesPerDivision * (most / 128) / this.VoltsDivision;

        return (short)((int)Math.Clamp(Math.Round(code), -most, most - 1) << (16 - this.AdcBits));
    }

    // The points an answer holds: from the start, every interval-th, at most ":WAVeform:POINt" of them.
    private long SentPoints
    {
        get
        {
            long interval = this.Count(":WAVeform:INTerval?");
            long there = Math.Max(0, (this.Record - this.Count(":WAVeform:STARt?") + interval - 1) / interval);
            long atMost = this.Count(":WAVeform:POINt?");

            return atMost > 0 ? Math.Min(atMost, there) : there;
        }
    }

    // The 346 bytes of the guide's "Explanation of the descriptor block".
    private byte[] Descriptor()
    {
        var block = new byte[346];

        Encoding.ASCII.GetBytes("WAVEDESC").CopyTo(block, 0);
        Encoding.ASCII.GetBytes("WAVEACE").CopyTo(block, 16);
        BinaryPrimitives.WriteInt16LittleEndian(block.AsSpan(32), (short)(this.SendsWords ? 1 : 0));
        BinaryPrimitives.WriteInt16LittleEndian(block.AsSpan(34), (short)(this.SendsHighByteFirst ? 1 : 0));
        BinaryPrimitives.WriteInt32LittleEndian(block.AsSpan(36), 346);
        BinaryPrimitives.WriteInt32LittleEndian(block.AsSpan(60), (int)this.SentPoints * (this.SendsWords ? 2 : 1));
        Encoding.ASCII.GetBytes("Siglent SDS").CopyTo(block, 76);
        BinaryPrimitives.WriteInt32LittleEndian(block.AsSpan(116), (int)(this.CountsThinnedPoints ? this.SentPoints : this.Record));
        BinaryPrimitives.WriteInt32LittleEndian(block.AsSpan(132), (int)this.Count(":WAVeform:STARt?"));
        BinaryPrimitives.WriteInt32LittleEndian(block.AsSpan(136), (int)this.Count(":WAVeform:INTerval?"));
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(156), (float)(this.VoltsDivision / this.Probe));
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(160), (float)(this.Offset / this.Probe));
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(164), (float)this.DescriptorCodesPerDivision);
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(168), (float)this.DescriptorAfterCodesPerDivision);
        BinaryPrimitives.WriteInt16LittleEndian(block.AsSpan(172), (short)this.AdcBits);
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(176), (float)(1 / this.SampleRate));
        BinaryPrimitives.WriteDoubleLittleEndian(block.AsSpan(180), NumberOf(this.State[":TIMebase:DELay?"]));
        BinaryPrimitives.WriteSingleLittleEndian(block.AsSpan(328), (float)this.Probe);
        return block;
    }

    // One look at its state: armed, ready, triggered, stopped after a single; by its mode while it runs.
    private string Status()
    {
        if (this.thisLooksSinceSingle < 0)
        {
            return !this.Running ? "Stop"
                : !this.NeverTriggers ? "Trig'd"
                : this.State[":TRIGger:MODE?"] == "AUTO" ? "Auto" : "Ready";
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

    private long Count(string setting) => long.Parse(this.State[setting], CultureInfo.InvariantCulture);

    private double TimeDiv => NumberOf(this.State[":TIMebase:SCALe?"]);

    // The channel's own numbers are answered with the probe's factor in them.
    private double VoltsDivision => NumberOf(this.State[":CHANnel1:SCALe?"]);

    private double Offset => NumberOf(this.State[":CHANnel1:OFFSet?"]);

    // The most the depth allows, at up to 2 GSa/s over the screen's ten divisions.
    public long Record => (long)Math.Min(DepthPoints(this.State[":ACQuire:MDEPth?"]), Math.Round(2e9 * 10 * this.TimeDiv));

    private double SampleRate => this.Record / (10 * this.TimeDiv);

    private static double DepthPoints(string word) =>
        NumberOf(word[..^1]) * (word[^1] switch { 'k' => 1e3, 'M' => 1e6, 'G' => 1e9, _ => throw new InvalidOperationException(word) });

    // "The current default precision is 3-digits": 5.00E-06.
    private static string ThreeDigits(double value) => value.ToString("0.00E+00", CultureInfo.InvariantCulture);
}
