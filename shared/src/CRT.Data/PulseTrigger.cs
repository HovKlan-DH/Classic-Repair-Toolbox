using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // A TRIGGER ON A PULSE'S WIDTH (owner request, 2026-12-03: "A pulse-width trigger would be the most useful one to add for a replay"):
    // high pulses or low ones, longer or shorter than a time - where a recording is looked at is the END of one (DeepReplay), as an
    // oscilloscope triggers on it. The replay's, and since 2026-12-04 the oscilloscope's too, set live (owner request: "the 3 trigger types
    // should be moved to there, and also be something that can be set by the scope") - VirtualScopeReader.SetTriggerAsync.
    //
    // As text "high<5E-07" or "low>1E-06" - what a baseline's view of its recording keeps (RecordingView), and a recording captured on one
    // (OscilloscopeRecordingHeader.TriggerPulse).
    // ###########################################################################################
    public sealed record PulseTrigger(bool High, bool Longer, double Seconds)
    {
        // Ten widths a decade, a nanosecond to a second.
        private static readonly double[] Widths = Enumerable.Range(-9, 9)
            .SelectMany(decade => new[] { 1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8 }.Select(step => Math.Round(step * Math.Pow(10, decade), 12)))
            .Append(1)
            .ToArray();

        public bool Takes(double width) => this.Longer ? width > this.Seconds : width < this.Seconds;

        // Its width so many steps longer - shorter, less than 0.
        public PulseTrigger Stepped(int steps)
        {
            double seconds = this.Seconds;

            for (int i = 0; i < Math.Abs(steps); i++)
            {
                seconds = PulseTrigger.Next(seconds, steps > 0) ?? seconds;
            }

            return this with { Seconds = seconds };
        }

        // The step over a width of `seconds` - or it, at the last.
        public static double Over(double seconds) => PulseTrigger.Next(seconds, longer: true) ?? Widths[^1];

        public string ToText() =>
            $"{(this.High ? "high" : "low")}{(this.Longer ? '>' : '<')}{this.Seconds.ToString("R", CultureInfo.InvariantCulture)}";

        public static PulseTrigger? TryRead(string? text)
        {
            string trimmed = (text ?? string.Empty).Trim();
            int at = trimmed.IndexOfAny(['<', '>']);

            if (at < 0 || !double.TryParse(trimmed[(at + 1)..], NumberStyles.Float, CultureInfo.InvariantCulture, out double seconds) ||
                !double.IsFinite(seconds) || seconds < Widths[0] / 2 || seconds > Widths[^1] * 2)
            {
                return null;
            }

            return trimmed[..at].Trim().ToLowerInvariant() switch
            {
                "high" => new PulseTrigger(true, trimmed[at] == '>', seconds),
                "low" => new PulseTrigger(false, trimmed[at] == '>', seconds),
                _ => null,
            };
        }

        private static double? Next(double from, bool longer)
        {
            List<double> onwards = Widths.Where(width => Math.Abs(width - from) > 1e-6 * from && (longer ? width > from : width < from)).ToList();

            return onwards.Count == 0 ? null : longer ? onwards.Min() : onwards.Max();
        }
    }
}
