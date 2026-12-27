using System;
using System.Globalization;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHAT THE POINTER SNAPS TO - the crosshair and a selection's ends - AND HOW FINELY IT READS: about a fiftieth of a division, the
    // 1-2-5 step at or over it - 0.02 V at 1 V a division, 0.05 V at 2 V, 10µs at 500µs a division, a pixel or so on most screens (owner
    // request, 2026-12-04: "I do think I need a more loose movement when hovering, so it should probably not snap so much, as I sometimes
    // want to be more precise about it"; a tenth of a volt from 500 mV to 5 V a division and a tenth of a division in time until then -
    // 2026-12-03: "if the V/DIV is 1V, then maybe it should snap to every x.1V and not show x.13V"). The lines stand there, and every value
    // beside them is said that finely - no more digits than the step has.
    //
    // A VIEW'S PLACE stays on a tenth of a division (SecondsStep): where a zoom or a drag leaves the trigger, which its times are counted from.
    // ###########################################################################################
    public static class ScopeSnap
    {
        // The pointer's steps a division, before they are rounded to a 1-2-5 step.
        public const int PointerStepsPerDivision = 50;

        // The volts the pointer snaps to.
        public static double VoltsStep(double voltsPerDivision) => ScopeSnap.Fine(voltsPerDivision);

        // The time the pointer snaps to.
        public static double PointerSecondsStep(double secondsPerDivision) => ScopeSnap.Fine(secondsPerDivision);

        // A view's place: a tenth of a division.
        public static double SecondsStep(double secondsPerDivision) => secondsPerDivision / 10;

        public static double To(double value, double step) =>
            step > 0 && double.IsFinite(value) ? Math.Round(value / step, MidpointRounding.AwayFromZero) * step : value;

        // ###########################################################################################
        // The 1-2-5 step at or over a fiftieth of `perDivision` - 0 for none.
        // ###########################################################################################
        public static double Fine(double perDivision)
        {
            if (!(perDivision > 0) || !double.IsFinite(perDivision))
            {
                return 0;
            }

            double wanted = perDivision / PointerStepsPerDivision;
            double decade = Math.Pow(10, Math.Floor(Math.Log10(wanted)));

            foreach (double step in new[] { 1.0, 2, 5 })
            {
                if (step * decade >= wanted * (1 - 1e-9))
                {
                    return ScopeSnap.Clean(step * decade);
                }
            }

            return ScopeSnap.Clean(10 * decade);
        }

        // ###########################################################################################
        // "3.82V", "-0.9V", "0.00V" - in volts to the step's own digits; under a hundredth of a volt a step in millivolts, "125mV", "12.5mV".
        // ###########################################################################################
        public static string VoltsText(double volts, double voltsPerDivision)
        {
            double step = ScopeSnap.VoltsStep(voltsPerDivision);
            double snapped = ScopeSnap.To(volts, step);

            // No "-0".
            snapped = Math.Abs(snapped) < step / 2 ? 0 : snapped;

            return step >= 0.01 * (1 - 1e-9)
                ? snapped.ToString("F" + ScopeSnap.DigitsOf(step).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) + "V"
                : (snapped * 1000).ToString("F" + ScopeSnap.DigitsOf(step * 1000).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) + "mV";
        }

        // The digits after the point a step has: 0.02 two, 5 none.
        public static int DigitsOf(double step) =>
            step > 0 ? Math.Clamp((int)Math.Ceiling(-Math.Log10(step) - 1e-9), 0, 9) : 0;

        // 2E-05 as 2E-05, not 2.0000000000000002E-05.
        private static double Clean(double step) => double.Parse(step.ToString("G12", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
    }
}
