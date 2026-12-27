using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    // What a scope triggers on, as CRT can set it again: an edge, rising or falling, or a pulse by its width (PulseTrigger).
    public sealed record ScopeTrigger(string Edge, PulseTrigger? Pulse)
    {
        // "a rising edge", "a high pulse longer than 1µs".
        public string Words => this.Pulse is { } pulse
            ? "a " + VirtualScopeWording.PulseWords(pulse)
            : TriggerEdges.Of(this.Edge) == TriggerEdges.Falling ? "a falling edge" : "a rising edge";
    }

    // ###########################################################################################
    // WHAT AN OSCILLOSCOPE TRIGGERS ON, BY THE MODEL'S OWN COMMANDS (owner request, 2026-12-04: "For the new SCPI commands then please
    // populate them in the "Edit my model", so everyone can find it for their scope. Plave it next after the "Set trigger level""; asked,
    // "Commands CRT uses"). The trigger types CRT sets - a rising or a falling edge, a high or a low pulse longer or shorter than a width -
    // and the readings it tells them by are values of the model, each with "Try it" (ScopeModelFields):
    //
    //   - A TRIGGER TYPE IS ONE VALUE, all the scope needs for it ("Trigger on a rising edge": its mode and its edge) - commands separated
    //     by ";", each starting with ":" (ScopeFormatting.SplitCommands sends them one by one) - a pulse's width where "{0}" stands.
    //   - NOTHING OF CRT'S OWN WHERE THE MODEL HAS NONE (owner request, the same day: "do not use any builtin commands") - a model read as
    //     Rigol DS has Rigol's written into it once instead (RigolDsCommands), where they are seen and changed, and any way of reading
    //     chosen in the editor its makers' (WaveformFamily.Commands).
    //   - THE ANSWERS ARE READ AS RIGOL SAYS THEM, whatever the scope: a model's way of reading turns its own words into those first
    //     (WaveformFamily.Read - Siglent's "RISing" is "POS", Keysight's "GREaterthan" of a positive pulse "PGR").
    //   - WHICH CHANNEL TRIGGERS IS NO PART OF A TYPE: the live screen reads channel 1 alone and sets that by commands of their own
    //     ("Edge trigger on channel 1" - DeepCaptureCommands) - so "Try it" and "Run full test suite", which put the trigger back as they
    //     found it (Read), never move it to another channel. Where a maker's commands cannot leave the channel out, they are tried only
    //     with the trigger on channel 1 already (MovesChannel).
    // ###########################################################################################
    public static class ScopeTriggerTypes
    {
        // The model's values of what it triggers on, in the editor's order.
        public static readonly IReadOnlyList<ScopeCommand> All =
        [
            ScopeCommand.QueryTriggerEdge,
            ScopeCommand.TriggerRisingEdge,
            ScopeCommand.TriggerFallingEdge,
            ScopeCommand.QueryPulseTrigger,
            ScopeCommand.QueryPulseWidthLonger,
            ScopeCommand.QueryPulseWidthShorter,
            ScopeCommand.TriggerHighPulseLonger,
            ScopeCommand.TriggerHighPulseShorter,
            ScopeCommand.TriggerLowPulseLonger,
            ScopeCommand.TriggerLowPulseShorter,
            ScopeCommand.QueryPulseTriggerLevel,
            ScopeCommand.SetPulseTriggerLevel,
        ];

        // The six that set a trigger type.
        public static readonly IReadOnlyList<ScopeCommand> Setting =
        [
            ScopeCommand.TriggerRisingEdge,
            ScopeCommand.TriggerFallingEdge,
            ScopeCommand.TriggerHighPulseLonger,
            ScopeCommand.TriggerHighPulseShorter,
            ScopeCommand.TriggerLowPulseLonger,
            ScopeCommand.TriggerLowPulseShorter,
        ];

        // The command setting `trigger`.
        public static ScopeCommand CommandOf(ScopeTrigger trigger)
        {
            ArgumentNullException.ThrowIfNull(trigger);

            return trigger.Pulse switch
            {
                { High: true, Longer: true } => ScopeCommand.TriggerHighPulseLonger,
                { High: true, Longer: false } => ScopeCommand.TriggerHighPulseShorter,
                { High: false, Longer: true } => ScopeCommand.TriggerLowPulseLonger,
                { High: false, Longer: false } => ScopeCommand.TriggerLowPulseShorter,
                null => TriggerEdges.Of(trigger.Edge) == TriggerEdges.Falling ? ScopeCommand.TriggerFallingEdge : ScopeCommand.TriggerRisingEdge,
            };
        }

        // ###########################################################################################
        // The reading a setting command's value is taken from - the scope's own, so that trying it changes nothing: a pulse's width for a
        // pulse, the pulse trigger's level for its level. Null for one that takes none.
        // ###########################################################################################
        public static ScopeCommand? ReadFor(ScopeCommand command) => command switch
        {
            ScopeCommand.TriggerHighPulseLonger or ScopeCommand.TriggerLowPulseLonger => ScopeCommand.QueryPulseWidthLonger,
            ScopeCommand.TriggerHighPulseShorter or ScopeCommand.TriggerLowPulseShorter => ScopeCommand.QueryPulseWidthShorter,
            ScopeCommand.SetPulseTriggerLevel => ScopeCommand.QueryPulseTriggerLevel,
            _ => null,
        };

        // The reading of the channel `trigger` looks at.
        public static ScopeCommand SourceOf(ScopeTrigger trigger)
        {
            ArgumentNullException.ThrowIfNull(trigger);

            return trigger.Pulse is null ? ScopeCommand.QueryEdgeTriggerSource : ScopeCommand.QueryPulseTriggerSource;
        }

        // ###########################################################################################
        // WHETHER SETTING `types`, AND `found` AFTER THEM, MOVES THE TRIGGER'S CHANNEL: a family whose commands name it in the type itself
        // (WaveformFamily.SetsTriggerChannel - Siglent's older series). "Try it" and "Run full test suite", which put the trigger back as
        // they found it, then set types only where it looks at channel 1 already (code review, 2026-12-20: found on channel 2, it was
        // "put back as found" on channel 1).
        // ###########################################################################################
        public static bool MovesChannel(ScopeCommands commands, IEnumerable<ScopeCommand> types, ScopeTrigger found)
        {
            ArgumentNullException.ThrowIfNull(commands);

            return types.Append(ScopeTriggerTypes.CommandOf(found)).Any(type => commands.Family.SetsTriggerChannel(commands[type]));
        }

        // A mode the scope answers for an edge, and for a pulse.
        public static bool IsEdgeMode(string? mode) => string.Equals(mode?.Trim(), "EDGE", StringComparison.OrdinalIgnoreCase);

        public static bool IsPulseMode(string? mode) => mode?.Trim().ToUpperInvariant() is "PULS" or "PULSE";

        // ###########################################################################################
        // WHAT THE SCOPE TRIGGERS ON, BY ITS ANSWERS - its mode, its edge, which pulse and the widths a pulse is longer or shorter than - null
        // for a trigger CRT cannot set again: another kind of trigger, either edge, a pulse between two widths, an answer it cannot read.
        // ###########################################################################################
        public static ScopeTrigger? Read(string? mode, string? edge, string? pulse, string? widthLonger, string? widthShorter)
        {
            if (ScopeTriggerTypes.IsEdgeMode(mode))
            {
                string slope = TriggerEdges.Of(edge);
                return slope is TriggerEdges.Rising or TriggerEdges.Falling ? new ScopeTrigger(slope, null) : null;
            }

            if (ScopeTriggerTypes.IsPulseMode(mode) && RigolPulseWhen.Read(pulse ?? string.Empty) is (bool high, bool longer)
                && double.TryParse(longer ? widthLonger : widthShorter, NumberStyles.Float, CultureInfo.InvariantCulture, out double width)
                && double.IsFinite(width) && width > 0)
            {
                // A pulse triggers at its end: a high one's is falling.
                return new ScopeTrigger(high ? TriggerEdges.Falling : TriggerEdges.Rising, new PulseTrigger(high, longer, width));
            }

            return null;
        }

        // ###########################################################################################
        // What `command` reads, said beside the scope's answer in "Try it" - null where nothing is to be said.
        // ###########################################################################################
        public static string? ReadingOf(ScopeCommand command, string answer) => command switch
        {
            ScopeCommand.QueryTriggerEdge => TriggerEdges.Of(answer) switch
            {
                TriggerEdges.Rising => "read as a rising edge",
                TriggerEdges.Falling => "read as a falling edge",
                TriggerEdges.Either => "read as either edge, which CRT does not set",
                _ => "CRT reads POS, NEG, POSITIVE, NEGATIVE, RISING or FALLING",
            },
            ScopeCommand.QueryPulseTrigger => RigolPulseWhen.Read(answer) is (bool high, bool longer)
                ? $"read as a {(high ? "high" : "low")} pulse {(longer ? "longer" : "shorter")} than a width"
                : "no pulse longer or shorter than one width, which is all CRT sets",
            _ => null,
        };
    }

}
