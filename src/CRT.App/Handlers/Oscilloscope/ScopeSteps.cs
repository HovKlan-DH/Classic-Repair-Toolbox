using System;
using System.Collections.Generic;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE SETTINGS AN OSCILLOSCOPE CAN BE SET TO, one after the other (owner request, 2026-12-03: "The T/DIV must follow the pre-defined
    // constant allowed timings ... it should only be possible to set it to something that can be set on scope") - what a replay's dials,
    // keys and wheel go by: the model's own lists, or, with no model or none of its own, the 1-2-5 steps every oscilloscope has.
    // Null where there is no further to go.
    // ###########################################################################################
    public static class ScopeSteps
    {
        // The 1-2-5 steps there are: a nanosecond to 1000 s, a millivolt to 100 V.
        private static readonly double[] TimeDivs = ScopeSteps.OneTwoFive(-9, 3).ToArray();
        private static readonly double[] VoltsDivs = ScopeSteps.OneTwoFive(-3, 2).ToArray();

        public static double? NextTimeDiv(OscilloscopeEntry? model, double seconds, bool longer) =>
            ScopeSteps.Next(ScopeValueMapper.TimeDivsOf(model), TimeDivs, seconds, longer);

        public static double? NextVoltsDiv(OscilloscopeEntry? model, double volts, bool more) =>
            ScopeSteps.Next(ScopeValueMapper.VoltsDivsOf(model), VoltsDivs, volts, more);

        // From between two of them - a scale set fine on the oscilloscope - the next one that way.
        private static double? Next(IReadOnlyList<double> models, IReadOnlyList<double> usual, double from, bool up)
        {
            List<double> onwards = (models.Count > 0 ? models : usual)
                .Where(value => Math.Abs(value - from) > 1e-6 * Math.Abs(value) && (up ? value > from : value < from))
                .ToList();

            return onwards.Count == 0 ? null : up ? onwards.Min() : onwards.Max();
        }

        private static IEnumerable<double> OneTwoFive(int fromDecade, int toDecade)
        {
            for (int decade = fromDecade; decade <= toDecade; decade++)
            {
                foreach (double step in new[] { 1.0, 2.0, 5.0 })
                {
                    double value = step * Math.Pow(10, decade);

                    if (decade < toDecade || step == 1)
                    {
                        yield return value;
                    }
                }
            }
        }
    }
}
