using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class LookingTimeTests
{
    private const int Frame = 16;

    private readonly LookingTime looking = new(3000, 100);

    [Fact]
    public void Looked_for_frame_after_frame_it_is_over_at_the_limit()
    {
        Assert.Equal(3000 / LookingTimeTests.Frame + 1, this.LooksUntilOver(from: 5000));
    }

    // *** A PHONE BUSY FOR LONGER THAN THE LIMIT NEVER LOOKED AGAIN (code review, 2026-12-31): *** the start
    // screen left, and the app had drawn nothing yet.
    [Fact]
    public void Time_in_which_it_was_not_looked_for_hardly_counts()
    {
        Assert.False(this.looking.IsOver(5000));
        Assert.False(this.looking.IsOver(15000));
        Assert.Equal((3000 - 100) / LookingTimeTests.Frame, this.LooksUntilOver(from: 15000 + LookingTimeTests.Frame));   // the first of these is a frame on already
    }

    // Slow all the way, it still ends.
    [Fact]
    public void Looked_for_now_and_then_it_is_over_after_some_looks()
    {
        for (int look = 0; look <= 30; look++)
            Assert.False(this.looking.IsOver(look * 1000));

        Assert.True(this.looking.IsOver(31000));
    }

    // The app was off the screen, or has no place to draw yet: from the start again.
    [Fact]
    public void Started_over_nothing_before_counts()
    {
        this.LooksUntilOver(from: 0);

        this.looking.StartOver();

        Assert.Equal(3000 / LookingTimeTests.Frame + 1, this.LooksUntilOver(from: 90000));
    }

    // How many looks after the first, a frame apart, it takes.
    private int LooksUntilOver(long from)
    {
        for (int look = 0; look < 1000; look++)
        {
            if (this.looking.IsOver(from + look * LookingTimeTests.Frame))
                return look;
        }

        throw new InvalidOperationException("It is never over.");
    }
}
