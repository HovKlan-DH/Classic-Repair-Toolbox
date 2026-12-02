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
}
