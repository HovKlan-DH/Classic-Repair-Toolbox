using System.Text;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// An oscilloscope recording's file (OscilloscopeRecording): every point back as it was, much smaller than it was - and
// nothing a file says trusted, as it comes from another server.
public sealed class OscilloscopeRecordingTests
{
    private static OscilloscopeRecordingHeader Header(int points) => new()
    {
        Points = points,
        SecondsPerPoint = 5e-10,
        FirstPointSeconds = -3.5e-4,
        VoltsPerCode = 0.04,
        ZeroCode = 51,
        MemoryPoints = Math.Max(points, 1_400_000),
        ScreenDivisions = 14,
        SecondsPerDivision = 5e-5,
        VoltsPerDivision = 1,
        ChannelOffset = -3,
        Coupling = "DC",
        TriggerLevel = 1.5,
        TriggerSlope = "POS",
        ScreenDivisionsDown = 10,
        CounterHertz = 985257.3,
    };

    // A pin as the oscilloscope sends it: a square wave and a little noise. Its own generator, so every run is the same.
    private static byte[] Codes(int points)
    {
        var random = new Random(7);
        var codes = new byte[points];
        for (int i = 0; i < points; i++)
        {
            codes[i] = (byte)((i % 2000 < 1000 ? 126 : 51) + (random.Next(10) == 0 ? random.Next(-1, 2) : 0));
        }

        return codes;
    }

    [Fact]
    public void Every_point_and_every_setting_comes_back_as_it_was()
    {
        byte[] codes = Codes(100_000);

        byte[] file = OscilloscopeRecording.Write(Header(codes.Length), codes);

        Assert.True(OscilloscopeRecording.TryRead(file, out OscilloscopeRecordingHeader header, out byte[] read, out string reason), reason);
        Assert.Equal(codes, read);
        Assert.Equal(Header(codes.Length), header);
        Assert.True(file.Length < codes.Length / 4, $"{file.Length} bytes for {codes.Length} points.");
    }

    // Every value a point can have, each after every other, and a recording of one point: the coder's own corners.
    [Fact]
    public void Any_points_at_all_come_back()
    {
        var all = new byte[256 * 256 * 2];
        for (int i = 0; i < all.Length; i++)
        {
            all[i] = (byte)(i % 2 == 0 ? i / 512 : i / 2 % 256);
        }

        var random = new Random(3);
        var noise = new byte[50_000];
        random.NextBytes(noise);

        foreach (byte[] codes in new[] { all, noise, [200], new byte[10_000], Enumerable.Repeat((byte)255, 10_000).ToArray() })
        {
            byte[] file = OscilloscopeRecording.Write(Header(codes.Length), codes);

            Assert.True(OscilloscopeRecording.TryRead(file, out _, out byte[] read, out string reason), reason);
            Assert.Equal(codes, read);
        }
    }

    // ###########################################################################################
    // Points that repeat a pattern every four, as the owner's DS2202A's do (its first real recordings, 2026-12-02): which of the
    // four a point is says what comes next where the point before alone does not - here 52 is followed by 51 or 53 - so a
    // steady pin costs next to nothing.
    // ###########################################################################################
    [Fact]
    public void A_pattern_every_four_points_is_coded_to_next_to_nothing()
    {
        byte[] codes = Enumerable.Range(0, 100_000).Select(i => (byte)(52 + (new[] { 0, -1, 0, 1 })[i % 4])).ToArray();

        byte[] file = OscilloscopeRecording.Write(Header(codes.Length), codes);

        Assert.InRange(file.Length, 1, 2_000);
        Assert.True(OscilloscopeRecording.TryRead(file, out _, out byte[] read, out string reason), reason);
        Assert.Equal(codes, read);
    }

    // A byte changed anywhere after the head, or the file cut short, is told - never shown as another pin.
    [Theory]
    [InlineData(0.3)]
    [InlineData(0.6)]
    [InlineData(0.999)]
    public void Points_changed_on_the_way_are_refused(double where)
    {
        byte[] file = OscilloscopeRecording.Write(Header(20_000), Codes(20_000));
        byte[] changed = [.. file];
        changed[(int)(changed.Length * where)] ^= 0x10;

        bool readable = OscilloscopeRecording.TryRead(changed, out _, out byte[] read, out string reason);

        Assert.True(!readable && reason.Length > 0 && read.Length == 0, "A changed recording was read.");
        Assert.False(OscilloscopeRecording.TryRead(file.AsSpan(0, file.Length / 2), out _, out _, out _));
        Assert.False(OscilloscopeRecording.TryRead(file.AsSpan(0, 20), out _, out _, out _));
        Assert.False(OscilloscopeRecording.TryRead([], out _, out _, out _));
    }

    // The server's check reads only a file's opening bytes: what it needs is enough, whatever the header holds.
    [Fact]
    public void The_header_is_read_from_the_opening_bytes_alone()
    {
        byte[] file = OscilloscopeRecording.Write(Header(1_000_000), Codes(1_000_000));

        Assert.True(file.Length > OscilloscopeRecording.BytesNeeded);
        Assert.True(OscilloscopeRecording.TryReadHeader(file.AsSpan(0, OscilloscopeRecording.BytesNeeded), out OscilloscopeRecordingHeader header, out _));
        Assert.Equal(1_000_000, header.Points);
    }

    // ###########################################################################################
    // A FILE CANNOT SAY WHAT NO RECORDING IS (Security): not more points than CRT will hold, however small the file, no scale
    // that is none, no words that are none - and no other file is one.
    // ###########################################################################################
    [Theory]
    [InlineData("{\"points\":0}")]
    [InlineData("{\"points\":-5}")]
    [InlineData("{\"points\":2000000000,\"memoryPoints\":2000000000,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14}")]
    [InlineData("{\"points\":10,\"memoryPoints\":5,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":0,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":-1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":3000}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"coupling\":\"<script>\"}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"triggerSlope\":null}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"screenDivisionsDown\":3000}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"counterHertz\":-1}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"triggerPulse\":\"wide\"}")]
    [InlineData("{\"points\":10,\"memoryPoints\":10,\"secondsPerPoint\":1,\"voltsPerCode\":1,\"secondsPerDivision\":1,\"voltsPerDivision\":1,\"screenDivisions\":14,\"triggerPulse\":\"high>1e-6\"}")]
    [InlineData("not json")]
    [InlineData("null")]
    [InlineData("[]")]
    public void A_header_no_recording_has_is_refused(string json)
    {
        byte[] head = Encoding.UTF8.GetBytes(json);
        byte[] file = [0x89, .. "CRTREC"u8, 0x0A, 1, (byte)head.Length, (byte)(head.Length >> 8), .. head, 0, 0, 0, 0, 0, 0, 0, 0];

        Assert.False(OscilloscopeRecording.TryReadHeader(file, out _, out string reason));
        Assert.NotEmpty(reason);
        Assert.False(OscilloscopeRecording.TryRead(file, out _, out _, out _));
    }

    // What the first recordings do not say (2026-12-03): 8 divisions down the screen, and no counter's number.
    [Fact]
    public void A_recording_from_before_says_nothing_of_the_counter_and_the_divisions_down()
    {
        byte[] file = OscilloscopeRecording.Write(Header(1_000) with { ScreenDivisionsDown = 0, CounterHertz = null }, Codes(1_000));
        string json = Encoding.UTF8.GetString(file, 11, file[9] | (file[10] << 8));

        Assert.DoesNotContain("screenDivisionsDown", json, StringComparison.Ordinal);
        Assert.DoesNotContain("counterHertz", json, StringComparison.Ordinal);
        Assert.True(OscilloscopeRecording.TryReadHeader(file, out OscilloscopeRecordingHeader header, out string reason), reason);
        Assert.Equal((0, null), (header.ScreenDivisionsDown, header.CounterHertz));
    }

    // ###########################################################################################
    // A capture triggered on a pulse says which (owner request, 2026-12-04: the trigger type "set by the scope"), so its replay starts on
    // that - written only for one, so every recording from before keeps its bytes.
    // ###########################################################################################
    [Fact]
    public void A_pulse_triggered_on_comes_back_and_an_edge_writes_none()
    {
        string pulse = new PulseTrigger(false, true, 2.5e-7).ToText();
        byte[] file = OscilloscopeRecording.Write(Header(1_000) with { TriggerPulse = pulse }, Codes(1_000));

        Assert.True(OscilloscopeRecording.TryRead(file, out OscilloscopeRecordingHeader header, out _, out string reason), reason);
        Assert.Equal(pulse, header.TriggerPulse);
        Assert.Equal(new PulseTrigger(false, true, 2.5e-7), PulseTrigger.TryRead(header.TriggerPulse));

        byte[] edge = OscilloscopeRecording.Write(Header(1_000), Codes(1_000));
        Assert.DoesNotContain("triggerPulse", Encoding.UTF8.GetString(edge, 11, edge[9] | (edge[10] << 8)), StringComparison.Ordinal);
    }

    // A field a later CRT adds is passed over; a later kind of file is said so.
    [Fact]
    public void A_later_field_is_passed_over_and_a_later_kind_is_refused()
    {
        byte[] file = OscilloscopeRecording.Write(Header(1_000), Codes(1_000));
        int length = file[9] | (file[10] << 8);
        string json = Encoding.UTF8.GetString(file, 11, length);
        byte[] later = Encoding.UTF8.GetBytes(json[..^1] + ",\"later\":{\"a\":[1,2]}}");
        byte[] withLater = [.. file[..9], (byte)later.Length, (byte)(later.Length >> 8), .. later, .. file[(11 + length)..]];

        Assert.True(OscilloscopeRecording.TryRead(withLater, out _, out byte[] codes, out string reason), reason);
        Assert.Equal(Codes(1_000), codes);

        file[8] = 2;
        Assert.False(OscilloscopeRecording.TryRead(file, out _, out _, out reason));
        Assert.Contains("newer kind", reason);
    }

    [Fact]
    public void A_header_that_does_not_say_what_the_points_are_is_never_written()
    {
        Assert.Throws<ArgumentException>(() => OscilloscopeRecording.Write(Header(10), new byte[9]));
        Assert.Throws<ArgumentException>(() => OscilloscopeRecording.Write(Header(10) with { VoltsPerCode = double.NaN }, new byte[10]));
    }

    [Theory]
    [InlineData("Scope baseline/U8_1_A0.crtrec", true)]
    [InlineData("Files/ab/abc.CRTREC", true)]
    [InlineData("Scope baseline/U8_1_A0.png", false)]
    [InlineData("crtrec", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void A_recording_is_told_by_its_name(string? path, bool isRecording) =>
        Assert.Equal(isRecording, OscilloscopeRecording.IsRecording(path));
}
