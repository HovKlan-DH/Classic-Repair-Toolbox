using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Where in a deep capture its trigger really is (DeepTrigger): a DS2202A keeps it some points after the memory's own 0 s.
public sealed class DeepTriggerTests
{
    // 1 ns a point, 0.04 V a code, 0 V at code 100; 0 s in the middle.
    private static WaveformPreamble Preamble(int count) => new(count, 1e-9, -count / 2 * 1e-9, 0, 0.04, 100, 0);

    private static double OffsetOf(byte[] codes, double? level = 1.5, string slope = "POS", long? memory = null)
    {
        WaveformPreamble preamble = Preamble(codes.Length);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", level, slope, "TD", [channel]);
        return DeepTrigger.OffsetOf(codes, preamble, memory ?? codes.Length, settings, channel);
    }

    // 0 V, and 3 V from the point at `edge` on - and back at `back`, when given.
    private static byte[] Edge(int edge, int count = 100_000, int? back = null) =>
        [.. Enumerable.Range(0, count).Select(i => (byte)(i >= edge && i < (back ?? count) ? 175 : 100))];

    // As measured: after it, at 140k and at 1.4M points - and before it, should a scope keep it there.
    [Theory]
    [InlineData(140_000, 134)]
    [InlineData(1_400_000, 1_027)]
    [InlineData(100_000, -90)]
    [InlineData(100_000, 0)]
    public void The_trigger_is_the_crossing_near_the_memorys_0(int count, int late)
    {
        Assert.Equal(late * 1e-9, OffsetOf(Edge((count / 2) + late, count)), 9);
    }

    // In the trigger's own direction, at its own level.
    [Fact]
    public void Only_a_crossing_in_the_triggers_direction_is_one()
    {
        byte[] pulse = Edge(50_020, back: 50_200);

        Assert.Equal(20e-9, OffsetOf(pulse, slope: "POS"), 9);
        Assert.Equal(200e-9, OffsetOf(pulse, slope: "NEG"), 9);
        Assert.Equal(20e-9, OffsetOf(pulse, slope: "RFAL"), 9);
        Assert.Equal(0, OffsetOf(pulse, level: 3.5));
    }

    // None near: forced, or the signal crosses only far away - it stays as the memory says. No level known, the same.
    [Fact]
    public void With_no_crossing_near_it_stays_as_the_memory_says()
    {
        Assert.Equal(0, OffsetOf(Edge(60_000)));
        Assert.Equal(0, OffsetOf(Enumerable.Repeat((byte)100, 100_000).ToArray()));
        Assert.Equal(0, OffsetOf(Edge(50_020), level: null));
        Assert.Equal(0, OffsetOf([100]));
    }

    // As near as the trigger was measured to lie, and no nearer to the other end of a short capture.
    [Fact]
    public void How_near_goes_by_the_memory()
    {
        Assert.Equal(1_656, DeepTrigger.WithinOf(1_400_000));
        Assert.Equal(396, DeepTrigger.WithinOf(140_000));
        Assert.Equal(0, OffsetOf(Edge(50_400)));
        Assert.Equal(400e-9, OffsetOf(Edge(50_400), memory: 1_400_000), 9);
        Assert.Equal(3e-9, OffsetOf(Edge(13, 20)), 9);
    }
}
