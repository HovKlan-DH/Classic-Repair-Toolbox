using System.Globalization;
using System.Text;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// WHAT THE SIMULATED OSCILLOSCOPES OF THE OTHER MAKERS SHARE (SimulatedKeysight, SimulatedRohdeSchwarz..., SimulatedSiglent...) - each
// an oscilloscope as its maker's programming guide says it answers, typed in here from the guide and NOT from CRT's reading of it
// (WaveformFamily): a command CRT spells another way than the guide is unknown to it, and fails the test that sent it.
//
// Every one shows the same signal on channel 1 - a square wave of 0 V and 5 V, a hundred points a period, low first - at 1 V a
// division with 0 V three divisions under the middle of its screen, triggered on its rising edge at 0.75 V. It keeps its own clock
// (Now), moved by what it sends, so a read speed can be measured without waiting.
// ###########################################################################################
internal abstract class SimulatedScope : IScopeClient
{
    public const double LowVolts = 0;
    public const double HighVolts = 5;

    // Everything sent, in order - commands and questions alike.
    public List<string> Sent { get; } = new();

    public TimeSpan Now { get; protected set; }

    // A pin that never crosses the trigger level: a single acquisition waits until a trigger is forced.
    public bool NeverTriggers { get; set; }

    public Task SendAsync(string commandText, CancellationToken cancellationToken)
    {
        this.Note(commandText);
        this.Take(commandText);
        return Task.CompletedTask;
    }

    public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
    {
        this.Note(commandText);
        return Task.FromResult(this.Answer(commandText));
    }

    public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
        this.OverTheConnectionAsync(commandText, null, cancellationToken);

    public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
        this.OverTheConnectionAsync(commandText, bytesOf, cancellationToken);

    // ###########################################################################################
    // A block as CRT's own connection reads it (ScopeScpiClient.ReadBinaryBlockAsync), the line end every answer closes with after it -
    // and anything left after that ends the session there, so it fails the test here: a block announced shorter than it is.
    // ###########################################################################################
    private async Task<byte[]> OverTheConnectionAsync(string commandText, Func<int, long>? bytesOf, CancellationToken cancellationToken)
    {
        this.Note(commandText);
        using var wire = new MemoryStream([.. this.Block(commandText), (byte)'\n']);
        byte[] block = await ScopeScpiClient.ReadBinaryBlockAsync(wire, bytesOf, cancellationToken);
        long left = wire.Length - wire.Position;

        return left == 1 ? block : throw new InvalidOperationException($"{left:N0} bytes were left behind the block of \"{commandText}\"");
    }

    // A command that answers nothing.
    protected abstract void Take(string command);

    // A question answered in a line.
    protected abstract string Answer(string query);

    // A question answered in a block of bytes, as the scope sends it: its header, and the bytes.
    protected abstract byte[] Block(string query);

    private void Note(string text)
    {
        lock (this.Sent)
        {
            this.Sent.Add(text);
        }
    }

    // Whether point `index` of the signal is high.
    protected static bool IsHigh(long index) => index % 100 >= 50;

    // "#" and the number of digits, the number of bytes in so many digits, then the bytes - less any words a scope says before it.
    // `announced` another number than the bytes there are, for a scope that counts something else.
    protected static byte[] BlockOf(byte[] data, int digits, int? announced = null) =>
    [
        .. Encoding.ASCII.GetBytes(
            "#" + digits.ToString(CultureInfo.InvariantCulture) + (announced ?? data.Length).ToString("D" + digits, CultureInfo.InvariantCulture)),
        .. data,
    ];

    // A command's header and its value: ":WAVeform:POINts 1000" is ":WAVeform:POINts" and "1000" - no value for a command without one.
    protected static (string Header, string Value) Split(string command)
    {
        int space = command.IndexOf(' ', StringComparison.Ordinal);

        return space < 0 ? (command, string.Empty) : (command[..space], command[(space + 1)..].Trim());
    }

    // A word in its short form, as a scope answers one it was sent in its long form: "CHANnel1" is "CHAN1", "NORMal" "NORM" - a
    // number as it was sent.
    protected static string Short(string value) =>
        value.Length > 0 && char.IsLetter(value[0]) ? new([.. value.Where(letter => !char.IsLower(letter))]) : value;

    // ###########################################################################################
    // Whether `sent` names what a guide writes as `known`, by SCPI's own rule: every word between two colons in its long form or
    // in its short one - the capitals and digits of the guide's spelling ("TRIGger:EDGE:LEVel?" is "TRIG:EDGE:LEV?" too) - capitals
    // aside, with a colon before the first word or none. So a model sending "TRIGGER:EDGE:LEVEL?" is understood, as a scope does.
    // ###########################################################################################
    internal static bool Names(string known, string sent)
    {
        string[] guide = known.TrimStart(':').Split(':');
        string[] words = sent.Trim().TrimStart(':').Split(':');

        if (guide.Length != words.Length)
        {
            return false;
        }

        for (int i = 0; i < guide.Length; i++)
        {
            string shortForm = new([.. guide[i].Where(letter => !char.IsLower(letter))]);

            if (!string.Equals(words[i], guide[i], StringComparison.OrdinalIgnoreCase) && !string.Equals(words[i], shortForm, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
        }

        return true;
    }

    // The guide's spelling among `known` of what `sent` names - null for one that is none of them.
    protected static string? InGuideSpelling(IEnumerable<string> known, string sent) => known.FirstOrDefault(one => Names(one, sent));

    protected static double NumberOf(string text) => double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);

    // A number as the guides' examples print one: "+5.00000000E-08".
    protected static string Nr3(double value, int digits = 8) =>
        (value < 0 ? string.Empty : "+") + value.ToString("0." + new string('0', digits) + "E+00", CultureInfo.InvariantCulture);
}
