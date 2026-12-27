using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A deep capture's read counted down between its reads (DeepReadCountdown; owner request, 2026-12-04: "about 6.2 secs left ... including
// showing e.g. "0.4 secs left"").
public sealed class DeepReadCountdownTests
{
    private static TimeSpan At(double seconds) => TimeSpan.FromSeconds(seconds);

    [Fact]
    public void Nothing_is_said_before_a_read_is_reported() => Assert.Null(new DeepReadCountdown(200_000).At(At(1)));

    // Before a quarter of a second of reads, by the model's speed: 1.4 MB at 200 kB/s is 7 seconds, 6.5 of them left half a second on.
    [Fact]
    public void At_first_it_counts_by_the_models_speed()
    {
        var countdown = new DeepReadCountdown(200_000);
        countdown.Reported(0, 1_400_000, At(0));

        Assert.Equal((0L, 1_400_000L, 7.0), countdown.At(At(0)));
        (long read, _, double left) = countdown.At(At(0.5))!.Value;
        Assert.Equal(100_000, read);
        Assert.Equal(6.5, left, 9);
    }

    // Once the reads themselves have taken a quarter of a second, by their own speed - here twice the model's.
    [Fact]
    public void Then_it_counts_by_the_speed_the_reads_came_at()
    {
        var countdown = new DeepReadCountdown(200_000);
        countdown.Reported(0, 1_400_000, At(0));
        countdown.Reported(400_000, 1_400_000, At(1));

        Assert.Equal(400_000, countdown.BytesPerSecond, 9);
        (long read, _, double left) = countdown.At(At(1.5))!.Value;
        Assert.Equal(600_000, read);
        Assert.Equal(2.0, left, 9);
    }

    // What it says never goes back - a read reported behind the estimate holds it - and never past all of it.
    [Fact]
    public void It_never_goes_back_nor_past_the_end()
    {
        var countdown = new DeepReadCountdown(200_000);
        countdown.Reported(0, 1_000_000, At(0));
        Assert.Equal(40_000, countdown.At(At(0.2))!.Value.Read);

        countdown.Reported(20_000, 1_000_000, At(0.2));
        Assert.True(countdown.At(At(0.2))!.Value.Read >= 40_000);

        Assert.Equal((1_000_000L, 1_000_000L, 0.0), countdown.At(At(60)));
    }

    // A speed of nothing - a model without one - still counts, by a byte a second rather than dividing by nothing.
    [Fact]
    public void A_speed_of_nothing_counts_by_a_byte_a_second()
    {
        var countdown = new DeepReadCountdown(0);
        countdown.Reported(0, 10, At(0));

        Assert.Equal(10, countdown.At(At(0))!.Value.SecondsLeft, 9);
    }
}
