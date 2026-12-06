using Handlers.DataHandling;
using System;

namespace Handlers.Oscilloscope
{
    public static class ScopeCommandResolver
    {
        // ###########################################################################################
        // Resolves a scope command enum to the SCPI command text defined by the selected scope entry:
        // the value its editor field names (ScopeModelFields - the command's key, the main file's name
        // for it), read off the entry by that name. No switch of its own (code review, 2026-10-29), and
        // nothing of CRT's own where the model has none (owner request, 2026-12-04: "do not use any
        // builtin commands") - an empty value is a command the model does not have.
        // ###########################################################################################
        public static string GetCommandText(OscilloscopeEntry oscilloscopeEntry, ScopeCommand command)
        {
            ArgumentNullException.ThrowIfNull(oscilloscopeEntry);

            return oscilloscopeEntry.ValueOf(ScopeModelFields.Of(command).Key);
        }

        // ###########################################################################################
        // Returns true when the scope command is expected to return a text response: every query but the screen picture
        // and the waveform's points, which come as a block of bytes.
        // ###########################################################################################
        public static bool ExpectsTextResponse(ScopeCommand command) => command is
            ScopeCommand.Identify or
            ScopeCommand.DrainErrorQueue or
            ScopeCommand.OperationComplete or
            ScopeCommand.QueryActiveTrigger or
            ScopeCommand.QueryTriggerMode or
            ScopeCommand.QueryTriggerLevel or
            ScopeCommand.QueryTimeDiv or
            ScopeCommand.QueryVoltsDiv or
            ScopeCommand.QueryTriggerEdge or
            ScopeCommand.QueryPulseTrigger or
            ScopeCommand.QueryPulseWidthLonger or
            ScopeCommand.QueryPulseWidthShorter or
            ScopeCommand.QueryPulseTriggerLevel or
            ScopeCommand.QueryEdgeTriggerSource or
            ScopeCommand.QueryPulseTriggerSource or
            ScopeCommand.QueryMemoryDepth or
            ScopeCommand.QuerySampleRate or
            ScopeCommand.QueryTriggerSweep or
            ScopeCommand.QueryTimeOffset or
            ScopeCommand.QueryChannelShown or
            ScopeCommand.QueryChannelOffset or
            ScopeCommand.QueryChannelCoupling or
            ScopeCommand.QueryWaveformSource or
            ScopeCommand.QueryWaveformMode or
            ScopeCommand.QueryWaveformFormat or
            ScopeCommand.QueryWaveformStart or
            ScopeCommand.QueryWaveformStop or
            ScopeCommand.QueryWaveformPreamble or
            ScopeCommand.QueryCounterSource or
            ScopeCommand.QueryCounterValue;
    }
}
