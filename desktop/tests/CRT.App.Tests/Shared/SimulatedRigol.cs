using System.Globalization;
using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// A RIGOL DS2202A AS "Test deep capture" MEETS IT (DeepCaptureTest; the deep capture plan, 2026-12-01): its settings answered
// as queries and set by their commands - a memory depth only while it runs, as the real one, which keeps the depth it had
// when one is set while stopped (measured 2026-11-30) - its screen of 1,400 points 14 divisions across, its memory read in
// blocks, and its own clock moving 5 us a point, the 200 KB/s measured. A single acquisition says "WAIT", "TD", then "STOP";
// its sample rate follows its depth and time per division. Shared by the logic's tests and the "Oscilloscope" tab's (Shared/,
// compiled into both).
// ###########################################################################################
internal sealed class SimulatedRigol : IScopeClient
{
    // The owner's oscilloscope as measured on 2026-11-30 and 2026-12-01.
    public static readonly DeepMemoryProfile Ds2202A =
        new(WaveformFamilies.RigolDs, [14_000, 140_000, 1_400_000, 14_000_000, 56_000_000], 14, 2e9, 250_000, 200_000);

    // A model with every command Rigol's (RigolDsCommands) - as a model read as Rigol DS is filled at launch.
    public static MainDocument.OscilloscopeRow Model => RigolDsCommands.Filled(new MainDocument.OscilloscopeRow());

    public static ScopeCommands Commands { get; } = ScopeCommands.Of(Model);

    // The same without "Force trigger" - a capture that waits for its trigger however long it takes.
    public static ScopeCommands NoForce { get; } = SimulatedRigol.CommandsWithout(ScopeCommand.ForceTrigger);

    // Rigol's commands but `left` - each a model's value left empty.
    public static ScopeCommands CommandsWithout(params ScopeCommand[] left) =>
        ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedRigol.Model, copy =>
        {
            foreach (ScopeCommand command in left)
            {
                ScopeModelFields.Of(command).Set(copy, string.Empty);
            }
        }));

    public Dictionary<string, string> State { get; } = new()
    {
        [":ACQuire:MDEPth?"] = "56000000",
        [":TRIGger:SWEep?"] = "AUTO",
        [":WAVeform:SOURce?"] = "CHAN1",
        [":WAVeform:MODE?"] = "NORM",
        [":WAVeform:FORMat?"] = "BYTE",
        [":WAVeform:STARt?"] = "1",
        [":WAVeform:STOP?"] = "1400",
        [":TIMebase:SCALe?"] = "5.000000e-06",
        [":TIMebase:OFFSet?"] = "0",
        [":TRIGger:MODE?"] = "EDGE",
        [":TRIGger:EDGe:SOURce?"] = "CHAN1",
        [":TRIGger:EDGe:LEVel?"] = "7.500000e-01",
        [":TRIGger:EDGe:SLOPe?"] = "POS",
        [":CHANnel1:DISPlay?"] = "1",
        [":CHANnel1:SCALe?"] = "1.000000e+00",
        [":CHANnel1:OFFSet?"] = "-3.000000e+00",
        [":CHANnel1:COUPling?"] = "DC",
        [":MEASure:COUNter:SOURce?"] = "CHAN1",
        [":MEASure:COUNter:VALue?"] = "9.852573e+05",
    };

    public bool Running { get; set; } = true;

    public IReadOnlyList<long> Depths { get; set; } = [14_000, 140_000, 1_400_000, 14_000_000, 56_000_000];

    // A quirk to prove the put-back check: once its memory was read it takes no read range at all, in any mode, until it
    // runs again - the range can only stay the memory's.
    public bool KeepsReadRange { get; set; }

    // The real one's, met on 2026-12-01: after a deep read, a read range sent while the waveform
    // reader is back in the screen's mode is refused - start and stop, sent twice, no error said - until it runs again;
    // in the memory's own mode, RAW, it takes one.
    public bool RefusesScreensReadRangeAfterADeepRead { get; set; }

    // What it says while it runs and nothing was armed: triggered, unless the pin never triggers ("AUTO", or "WAIT" in its
    // normal sweep).
    public string IdleStatus { get; set; } = "TD";

    // Its screen at one level - else it changes.
    public bool ScreenIsSteady { get; set; }

    // And after ":RUN" it says "STOP" for this many looks - some 0.3 s on the real one - before it says it runs.
    public int LooksStoppedAfterRun { get; set; }

    // A read range left past the screen's points (a build of 2026-12-01 left it so): the screen's read sends none.
    public bool SendsNoScreenPoints { get; set; }

    // The time between two of its screen's 1,400 points, as its preamble says it: 5e-08 at 5us/div is 14 divisions across - a
    // DS1000Z's 12 are 4.2857e-08 (what "Test deep capture" measures - DeepCaptureTest.DivisionsAcross).
    public string ScreenTimeStep { get; set; } = "5e-08";

    public List<string> Sent { get; } = new();

    public TimeSpan Now { get; private set; }

    private int thisLooksSinceSingle = -1;
    private bool thisDeepReadDone;
    private int thisStoppedLooksLeft;

    public Task SendAsync(string commandText, CancellationToken cancellationToken)
    {
        lock (this.Sent)
        {
            this.Sent.Add(commandText);
        }

        switch (commandText)
        {
            case ":RUN":
                this.Running = true;
                this.thisLooksSinceSingle = -1;
                this.thisStoppedLooksLeft = this.LooksStoppedAfterRun;
                this.thisDeepReadDone = false;
                return Task.CompletedTask;
            case ":STOP":
                this.Running = false;
                return Task.CompletedTask;
            case ":SINGle":
                this.Running = false;
                this.thisLooksSinceSingle = 0;
                return Task.CompletedTask;
            case ":TFORce":
                return Task.CompletedTask;
        }

        int space = commandText.IndexOf(' ', StringComparison.Ordinal);
        string header = commandText[..space];
        string value = commandText[(space + 1)..];
        if (header == ":ACQuire:MDEPth")
        {
            if (this.Running && (value == "AUTO" || this.Depths.Contains(long.Parse(value, CultureInfo.InvariantCulture))))
            {
                this.State[":ACQuire:MDEPth?"] = value;
            }
        }
        else if (header is ":WAVeform:STARt" or ":WAVeform:STOP"
                 && this.thisDeepReadDone && (this.KeepsReadRange || (this.RefusesScreensReadRangeAfterADeepRead && !this.IsRaw)))
        {
            // Not taken.
        }
        else
        {
            this.State[header + "?"] = value;
        }

        return Task.CompletedTask;
    }

    public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
    {
        lock (this.Sent)
        {
            this.Sent.Add(commandText);
        }

        // Answered in some 5 ms of its own clock, as the real one's (2026-12-01) - a read speed timed past the memory's last
        // block, into the put-back, comes out slower.
        if (commandText == "*OPC?")
        {
            this.Now += TimeSpan.FromMilliseconds(5);
            return Task.FromResult("1");
        }

        if (commandText == ":TRIGger:STATus?")
        {
            string status = this.thisLooksSinceSingle >= 0
                ? (this.thisLooksSinceSingle++) switch { 0 => "WAIT", 1 => "TD", _ => "STOP" }
                : this.thisStoppedLooksLeft > 0 ? this.StoppedLook()
                : this.Running ? this.IdleStatus : "STOP";
            return Task.FromResult(status);
        }

        // A fixed depth fills at the fastest rate the time per division allows, as measured on the DS2202A: 2 GSa/s at most.
        if (commandText == ":ACQuire:SRATe?")
        {
            double timeDiv = double.Parse(this.State[":TIMebase:SCALe?"], CultureInfo.InvariantCulture);
            return Task.FromResult(Math.Min(2e9, this.Depth / (14 * timeDiv)).ToString("E6", CultureInfo.InvariantCulture));
        }

        if (commandText == ":WAVeform:PREamble?")
        {
            long depth = this.Depth;
            return Task.FromResult(this.IsRaw
                ? $"0,2,{depth},1,5e-10,{(-depth / 2 * 5e-10).ToString("R", CultureInfo.InvariantCulture)},0,4e-02,-76,127"
                : $"0,0,1400,1,{this.ScreenTimeStep},-3.5e-05,0,4e-02,-76,127");
        }

        return Task.FromResult(this.State[commandText]);
    }

    public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
    {
        lock (this.Sent)
        {
            this.Sent.Add(commandText);
        }

        long count = this.IsRaw
            ? long.Parse(this.State[":WAVeform:STOP?"], CultureInfo.InvariantCulture) - long.Parse(this.State[":WAVeform:STARt?"], CultureInfo.InvariantCulture) + 1
            : this.SendsNoScreenPoints ? 0 : 1400;
        this.Now += TimeSpan.FromSeconds(count / 200_000.0);
        this.thisDeepReadDone |= this.IsRaw;
        byte[] points = Enumerable.Range(0, (int)count).Select(i => (byte)(i % 100 < 50 || (this.ScreenIsSteady && !this.IsRaw) ? 51 : 126)).ToArray();
        return Task.FromResult<byte[]>([.. Encoding.ASCII.GetBytes("#9" + count.ToString("D9", CultureInfo.InvariantCulture)), .. points]);
    }

    private string StoppedLook()
    {
        this.thisStoppedLooksLeft--;
        return "STOP";
    }

    private bool IsRaw => this.State[":WAVeform:MODE?"].StartsWith("RAW", StringComparison.OrdinalIgnoreCase);

    private long Depth => long.Parse(this.State[":ACQuire:MDEPth?"], CultureInfo.InvariantCulture);
}
