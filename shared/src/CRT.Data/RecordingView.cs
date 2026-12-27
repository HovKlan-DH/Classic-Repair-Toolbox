using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // THE VIEW A BASELINE'S PICTURE IS DRAWN OF ITS RECORDING BY (owner request, 2026-12-02: "For the static image ... I want to select
    // that view (by zooming and changing trigger og T/DIV etc.)"): time and volts per division, trigger level and edge ("rising", "falling",
    // "either" - null the captured one) or the pulses triggered on (PulseTrigger), which trigger of the recording it is drawn around (TriggerSeconds, from the
    // capture's own), how far the middle of the screen is from that trigger (TimeOffset, in seconds, more than 0 later - the trigger stands
    // left of the middle; owner request, 2026-12-04: zoomed where the pointer is, "it is okay to move the horizontal trigger outside of view")
    // and how many divisions its 0 V was moved up from where it was captured. As captured there is none.
    //
    // KEPT ON THE BASELINE'S ROW (ComponentImageEntry.ThumbnailView), never in its recording: setting it uploads nothing again and is
    // a step as any. The row's T/DIV, V/DIV and trigger level are set to the view's with it (owner decision, the same day), as they are
    // read beside the picture; what the oscilloscope was set to as it was captured is the recording's own.
    //
    // As text "timeDiv=5E-07; voltsDiv=1; trigger=0.75; edge=falling; triggerAt=2.6E-05; offset=1E-06; zero=0.4", its offset only when it
    // has one - what cannot be read, or is no view (anybody can type it into the table), is none, and the picture is drawn as captured.
    // ###########################################################################################
    public sealed record RecordingView(
        double SecondsPerDivision, double VoltsPerDivision, double? TriggerLevel, double TriggerSeconds, double ZeroDivisions, string? Edge = null,
        PulseTrigger? Pulse = null, double TimeOffset = 0)
    {
        private static readonly string[] Edges = ["rising", "falling", "either"];

        // What a view can be: a picture is drawn of whatever it says.
        private const double LeastSecondsPerDivision = 1e-13;
        private const double MostSecondsPerDivision = 1e4;
        private const double LeastVoltsPerDivision = 1e-6;
        private const double MostVolts = 1e6;
        private const double MostSeconds = 1e5;
        private const double MostDivisions = 100;

        public string ToText()
        {
            var parts = new List<string>
            {
                RecordingView.Part("timeDiv", this.SecondsPerDivision),
                RecordingView.Part("voltsDiv", this.VoltsPerDivision),
            };

            if (this.TriggerLevel is double level)
            {
                parts.Add(RecordingView.Part("trigger", level));
            }

            if (this.Edge is not null)
            {
                parts.Add($"edge={this.Edge}");
            }

            if (this.Pulse is not null)
            {
                parts.Add($"pulse={this.Pulse.ToText()}");
            }

            parts.Add(RecordingView.Part("triggerAt", this.TriggerSeconds));

            if (this.TimeOffset != 0)
            {
                parts.Add(RecordingView.Part("offset", this.TimeOffset));
            }

            parts.Add(RecordingView.Part("zero", this.ZeroDivisions));

            return string.Join("; ", parts);
        }

        public static RecordingView? TryRead(string? text)
        {
            var values = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            string? edge = null;
            PulseTrigger? pulse = null;

            foreach (string part in (text ?? string.Empty).Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            {
                string[] sides = part.Split('=', 2, StringSplitOptions.TrimEntries);

                if (sides.Length == 2 && edge is null && sides[0].Equals("edge", StringComparison.OrdinalIgnoreCase))
                {
                    edge = Edges.FirstOrDefault(known => known.Equals(sides[1], StringComparison.OrdinalIgnoreCase));

                    if (edge is null)
                    {
                        return null;
                    }

                    continue;
                }

                if (sides.Length == 2 && pulse is null && sides[0].Equals("pulse", StringComparison.OrdinalIgnoreCase))
                {
                    pulse = PulseTrigger.TryRead(sides[1]);

                    if (pulse is null)
                    {
                        return null;
                    }

                    continue;
                }

                if (sides.Length != 2 ||
                    !double.TryParse(sides[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                    !double.IsFinite(value) ||
                    !values.TryAdd(sides[0], value))
                {
                    return null;
                }
            }

            if (!values.TryGetValue("timeDiv", out double time) || time is < LeastSecondsPerDivision or > MostSecondsPerDivision ||
                !values.TryGetValue("voltsDiv", out double volts) || volts is < LeastVoltsPerDivision or > MostVolts)
            {
                return null;
            }

            double? level = values.TryGetValue("trigger", out double trigger) ? trigger : null;
            double at = values.GetValueOrDefault("triggerAt");
            double offset = values.GetValueOrDefault("offset");
            double zero = values.GetValueOrDefault("zero");

            return Math.Abs(level ?? 0) > MostVolts || Math.Abs(at) > MostSeconds || Math.Abs(offset) > MostSeconds || Math.Abs(zero) > MostDivisions
                ? null
                : new RecordingView(time, volts, level, at, zero, edge, pulse, offset);
        }

        private static string Part(string name, double value) => $"{name}={value.ToString("R", CultureInfo.InvariantCulture)}";
    }
}
