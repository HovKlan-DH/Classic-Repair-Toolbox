using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Whether the oscilloscope is still there, from the pings sent to it (ScopePresence; owner report, 2026-12-02).
public sealed class ScopePresenceTests
{
    private static readonly TimeSpan LongAgo = TimeSpan.FromMinutes(1);

    private static List<bool> Missed(ScopePresence presence, int pings, bool isTalking = false, TimeSpan? sinceAnswer = null) =>
        [.. Enumerable.Range(0, pings).Select(_ => presence.IsThere(false, isTalking, sinceAnswer ?? LongAgo))];

    // One late ping, or three, drop nothing - and the next answered one starts the count again.
    [Fact]
    public void A_few_pings_missed_are_no_scope_gone()
    {
        var presence = new ScopePresence();

        Assert.All(Missed(presence, ScopePresence.MissedPings - 1), Assert.True);
        Assert.True(presence.IsThere(true, false, LongAgo));
        Assert.All(Missed(presence, ScopePresence.MissedPings - 1), Assert.True);
        Assert.Equal([false, false], Missed(presence, 2));
    }

    // Being talked to, or having just answered, it is there whatever the pings say: a DS2202A sending its memory answers none.
    [Fact]
    public void A_scope_that_is_talked_to_or_has_just_answered_is_there()
    {
        var presence = new ScopePresence();

        Assert.All(Missed(presence, 40, isTalking: true), Assert.True);
        Assert.All(Missed(presence, 40, sinceAnswer: TimeSpan.FromSeconds(1)), Assert.True);
        Assert.False(presence.IsThere(false, false, ScopePresence.AnsweredWithin));
    }

    // Gone, it is back with the first ping it answers - not by a command under way, which is the attempt to connect.
    [Fact]
    public void Gone_it_is_back_with_the_first_ping_answered()
    {
        var presence = new ScopePresence();
        Missed(presence, ScopePresence.MissedPings);

        Assert.False(presence.IsThere(false, true, TimeSpan.Zero));
        Assert.True(presence.IsThere(true, false, null));
    }

    // Never answered a command: the pings alone tell.
    [Fact]
    public void With_nothing_answered_yet_the_pings_tell()
    {
        var presence = new ScopePresence();

        Assert.Equal(
            [true, true, true, false],
            Enumerable.Range(0, 4).Select(_ => presence.IsThere(false, false, null)));
    }
}
