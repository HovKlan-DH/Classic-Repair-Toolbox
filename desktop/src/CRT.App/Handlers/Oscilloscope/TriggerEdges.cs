using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE EDGES AN EDGE TRIGGER TRIGGERS ON (owner request, 2026-12-03: "show all the different possibilities the scope has for trigger
    // point, meaning e.g. "trigger edge up" and "down""): rising, falling, or either - by a Rigol's own words for them, as it is asked
    // and set by them and a recording keeps them.
    // ###########################################################################################
    public static class TriggerEdges
    {
        public const string Rising = "POS";
        public const string Falling = "NEG";
        public const string Either = "RFAL";

        // One of the three, however it is spelt - "" for anything else.
        public static string Of(string? slope) => (slope ?? string.Empty).Trim().ToUpperInvariant() switch
        {
            "POS" or "POSITIVE" or "RISING" => Rising,
            "NEG" or "NEGATIVE" or "FALLING" => Falling,
            "RFAL" or "RFALL" or "EITHER" => Either,
            _ => string.Empty,
        };

        // "rising", "falling", "either" - what a recording's view is kept by (RecordingView).
        public static string Word(string edge) => TriggerEdges.Of(edge) switch
        {
            Rising => "rising",
            Falling => "falling",
            Either => "either",
            _ => string.Empty,
        };
    }
}
