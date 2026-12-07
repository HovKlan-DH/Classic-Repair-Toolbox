using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What of the oscilloscope's memory a deep capture reads, and in which blocks (DeepMemoryPlan).
public sealed class DeepMemoryPlanTests
{
    // 600,000 points 0.1 us apart from -30 ms: the trigger is point 300,000 (counting from 0), the 100,000 around it from
    // point 250,001 counting from 1, as the oscilloscope does.
    [Fact]
    public void The_part_around_the_trigger_is_centred_on_it()
    {
        WaveformPreamble memory = WaveformPreamble.TryParse("0,2,600000,1,1e-07,-3e-02,0,4e-02,-76,127")!;

        Assert.Equal((250_001L, 100_000L), DeepMemoryPlan.Range(memory, 100_000));
        Assert.Equal((1L, 600_000L), DeepMemoryPlan.Range(memory, null));
        Assert.Equal((1L, 600_000L), DeepMemoryPlan.Range(memory, 1_000_000));
    }

    // ###########################################################################################
    // *** A MEMORY NO OSCILLOSCOPE HOLDS IS REFUSED, NOT READ INTO (code review, 2026-12-07, Security). *** The preamble's point
    // count sized the array the memory is read into, unchecked - a faulty device, or anything answering at the address typed, had
    // CRT set aside up to 2 GB. The deepest memory of the oscilloscopes CRT reads, 500 million points, passes; more is refused.
    // ###########################################################################################
    [Fact]
    public void A_memory_deeper_than_any_oscilloscope_holds_is_refused()
    {
        WaveformPreamble deepest = WaveformPreamble.TryParse("0,2,500000000,1,1e-09,-3e-04,0,4e-02,-76,127")!;
        WaveformPreamble spoofed = WaveformPreamble.TryParse("0,2,2000000000,1,1e-09,-3e-04,0,4e-02,-76,127")!;

        Assert.Equal((1L, 500_000_000L), DeepMemoryPlan.Range(deepest, null));
        Assert.Throws<InvalidOperationException>(() => DeepMemoryPlan.Range(spoofed, null));
        Assert.Throws<InvalidOperationException>(() => DeepMemoryPlan.Range(spoofed, 100_000));
    }

    // A trigger near an end: the part is moved inside the memory.
    [Fact]
    public void A_part_that_would_stick_out_is_moved_inside_the_memory()
    {
        WaveformPreamble early = WaveformPreamble.TryParse("0,2,600000,1,1e-07,-1e-03,0,4e-02,-76,127")!;
        WaveformPreamble late = WaveformPreamble.TryParse("0,2,600000,1,1e-07,-5.9e-02,0,4e-02,-76,127")!;

        Assert.Equal((1L, 100_000L), DeepMemoryPlan.Range(early, 100_000));
        Assert.Equal((500_001L, 100_000L), DeepMemoryPlan.Range(late, 100_000));
    }

    [Fact]
    public void The_part_is_read_in_blocks_the_last_one_shorter()
    {
        Assert.Equal(
            [(1L, 250_000L), (250_001L, 250_000L), (500_001L, 100_000L)],
            DeepMemoryPlan.Blocks(1, 600_000, 250_000));
    }

    // In an automatic run the points round the trigger come first, then what is before them and what is after - every point once.
    [Theory]
    [InlineData("0,2,600000,1,1e-09,-3e-04,0,4e-02,-76,127", 275_001L)]
    [InlineData("0,2,600000,1,1e-09,0,0,4e-02,-76,127", 1L)]
    [InlineData("0,2,600000,1,1e-09,-6e-04,0,4e-02,-76,127", 550_001L)]
    public void The_points_round_the_trigger_are_read_first(string preamble, long first)
    {
        WaveformPreamble memory = WaveformPreamble.TryParse(preamble)!;

        List<(long Start, long Count)> blocks = [.. DeepMemoryPlan.BlocksFromTheTrigger(memory, 1, 600_000, 250_000, 50_000)];

        Assert.Equal((first, 50_000L), blocks[0]);
        Assert.All(blocks, block => Assert.InRange(block.Count, 1, 250_000));
        Assert.Equal(600_000, blocks.Sum(block => block.Count));
        Assert.Equal(
            Enumerable.Range(1, 600_000).Select(point => (long)point),
            blocks.SelectMany(block => Enumerable.Range(0, (int)block.Count).Select(i => block.Start + i)).Order());
    }

    // A memory no longer than that is one block.
    [Fact]
    public void A_memory_shorter_than_the_first_points_is_one_block() =>
        Assert.Equal([(1L, 14_000L)], DeepMemoryPlan.BlocksFromTheTrigger(WaveformPreamble.TryParse("0,2,14000,1,1e-09,-7e-06,0,4e-02,-76,127")!, 1, 14_000, 250_000, 50_000));
}
