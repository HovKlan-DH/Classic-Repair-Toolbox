using Avalonia;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// A FINGER SWIPED SIDEWAYS TO THE PICTURE BEFORE OR AFTER (owner request, 2026-12-11: "swipe
// left/right to go to next/previous pin/image"): at least Distance points across, and plainly
// more across than up or down - so a finger scrolling the notes, or a careless tap, is not one.
// Leftwards is the next picture, as a page turns.
// ###########################################################################################
public static class SwipeRule
{
    public const double Distance = 50;

    // +1: the next picture; -1: the one before; 0: no swipe.
    public static int StepOf(Vector moved)
    {
        double across = Math.Abs(moved.X);

        if (across < SwipeRule.Distance || across < 2 * Math.Abs(moved.Y))
            return 0;

        return moved.X < 0 ? 1 : -1;
    }
}
