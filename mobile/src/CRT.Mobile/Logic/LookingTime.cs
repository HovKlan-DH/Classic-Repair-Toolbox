namespace CRT.Mobile.Logic;

// ###########################################################################################
// HOW LONG SOMETHING LOOKED FOR AGAIN AND AGAIN HAS NOT BEEN FOUND: the app's first picture, which
// Android's start screen waits for (AndroidStartScreen) - and leaves without, on a phone that never says
// it is there. Times are in milliseconds.
//
// *** ONLY TIME IN WHICH IT WAS LOOKED FOR COUNTS (code review, 2026-12-31). *** By the clock alone, a
// phone busy for longer than the limit between two looks - making the first page - had the start screen
// leave without another look, and showed the black it is there to hide. So the time between two looks
// counts for a little at the most, however long it was.
// ###########################################################################################
public sealed class LookingTime(long most, long mostBetweenLooks)
{
    private long? last;
    private long looked;

    // Asked at each look, before it is made.
    public bool IsOver(long now)
    {
        this.looked += Math.Min(now - (this.last ?? now), mostBetweenLooks);
        this.last = now;
        return this.looked > most;
    }

    public void StartOver() => (this.last, this.looked) = (null, 0);
}
