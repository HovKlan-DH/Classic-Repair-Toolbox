using System;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // HOW FAR A DIAL TURNS (ScopeDial, 2026-11-30): a wheel notch is a step, a drag
    // up or down a step every DragPixelsPerStep - each counted as whole steps, what is left over kept for the next move, so
    // a touchpad's small wheel deltas and a slow drag still add up to steps, and none is lost or counted twice.
    // ###########################################################################################
    public static class DialTurns
    {
        public const double WheelPerStep = 1.0;
        public const double DragPixelsPerStep = 14.0;

        // ###########################################################################################
        // Adds `amount` to `carried` and takes the whole steps out of it - toward zero, so a turn back cancels what was
        // carried - leaving the remainder carried.
        // ###########################################################################################
        public static int Take(ref double carried, double amount, double perStep)
        {
            if (perStep <= 0 || !double.IsFinite(amount))
            {
                return 0;
            }

            carried += amount;
            int steps = (int)Math.Truncate(carried / perStep);
            carried -= steps * perStep;
            return steps;
        }
    }
}
