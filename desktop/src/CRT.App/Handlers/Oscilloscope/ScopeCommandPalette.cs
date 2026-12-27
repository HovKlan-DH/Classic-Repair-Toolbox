using System;
using System.Collections.Generic;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // Every command of a model, a value of its own each (ScopeModelFields) - the ones a deep capture sends among them since 2026-12-04
    // (DeepCaptureCommands), as nothing CRT sends a scope is built into CRT (owner request: "do not use any builtin commands").
    public enum ScopeCommand
    {
        Identify,
        DrainErrorQueue,
        OperationComplete,
        ClearStatistics,
        QueryActiveTrigger,
        Stop,
        Single,
        ForceTrigger,
        Run,
        QueryTriggerMode,
        QueryTriggerLevel,
        SetTriggerLevel,
        QueryTriggerEdge,
        TriggerRisingEdge,
        TriggerFallingEdge,
        QueryPulseTrigger,
        QueryPulseWidthLonger,
        QueryPulseWidthShorter,
        TriggerHighPulseLonger,
        TriggerHighPulseShorter,
        TriggerLowPulseLonger,
        TriggerLowPulseShorter,
        QueryPulseTriggerLevel,
        SetPulseTriggerLevel,
        QueryEdgeTriggerSource,
        EdgeTriggerOnChannel1,
        QueryPulseTriggerSource,
        PulseTriggerOnChannel1,
        QueryTimeDiv,
        SetTimeDiv,
        QueryVoltsDiv,
        SetVoltsDiv,
        DumpImage,
        QueryMemoryDepth,
        SetMemoryDepth,
        QuerySampleRate,
        QueryTriggerSweep,
        SetTriggerSweep,
        QueryTimeOffset,
        QueryChannelShown,
        QueryChannelOffset,
        SetChannelOffset,
        QueryChannelCoupling,
        QueryWaveformSource,
        SetWaveformSource,
        WaveformFromChannel1,
        QueryWaveformMode,
        SetWaveformMode,
        WaveformFromScreen,
        WaveformFromMemory,
        QueryWaveformFormat,
        SetWaveformFormat,
        WaveformAsBytes,
        QueryWaveformStart,
        SetWaveformStart,
        QueryWaveformStop,
        SetWaveformStop,
        QueryWaveformPreamble,
        QueryWaveformData,
        QueryCounterSource,
        QueryCounterValue,
    }

    // A palette per command, named as the command is (PaletteOf).
    public enum ScopeCommandPalette
    {
        Identify,
        DrainErrorQueue,
        OperationComplete,
        ClearStatistics,
        QueryActiveTrigger,
        Stop,
        Single,
        ForceTrigger,
        Run,
        QueryTriggerMode,
        QueryTriggerLevel,
        SetTriggerLevel,
        QueryTriggerEdge,
        TriggerRisingEdge,
        TriggerFallingEdge,
        QueryPulseTrigger,
        QueryPulseWidthLonger,
        QueryPulseWidthShorter,
        TriggerHighPulseLonger,
        TriggerHighPulseShorter,
        TriggerLowPulseLonger,
        TriggerLowPulseShorter,
        QueryPulseTriggerLevel,
        SetPulseTriggerLevel,
        QueryEdgeTriggerSource,
        EdgeTriggerOnChannel1,
        QueryPulseTriggerSource,
        PulseTriggerOnChannel1,
        QueryTimeDiv,
        SetTimeDiv,
        QueryVoltsDiv,
        SetVoltsDiv,
        DumpImage,
        QueryMemoryDepth,
        SetMemoryDepth,
        QuerySampleRate,
        QueryTriggerSweep,
        SetTriggerSweep,
        QueryTimeOffset,
        QueryChannelShown,
        QueryChannelOffset,
        SetChannelOffset,
        QueryChannelCoupling,
        QueryWaveformSource,
        SetWaveformSource,
        WaveformFromChannel1,
        QueryWaveformMode,
        SetWaveformMode,
        WaveformFromScreen,
        WaveformFromMemory,
        QueryWaveformFormat,
        SetWaveformFormat,
        WaveformAsBytes,
        QueryWaveformStart,
        SetWaveformStart,
        QueryWaveformStop,
        SetWaveformStop,
        QueryWaveformPreamble,
        QueryWaveformData,
        QueryCounterSource,
        QueryCounterValue,
    }

    public static class ScopeCommandPaletteDefinitions
    {
        // ###########################################################################################
        // Each palette: its command alone where it asks something - the scope's answer is the outcome - and where it changes something,
        // the command, then the model's "Finished" and "Last error", so whether the scope took it is known.
        // ###########################################################################################
        private static readonly IReadOnlyDictionary<ScopeCommandPalette, ScopeCommand[]> CommandPalettes =
            Enum.GetValues<ScopeCommand>().ToDictionary(
                command => Enum.Parse<ScopeCommandPalette>(command.ToString()),
                command => ScopeCommandPaletteDefinitions.Asks(command)
                    ? new[] { command }
                    : new[] { command, ScopeCommand.OperationComplete, ScopeCommand.DrainErrorQueue });

        // The commands that ask: an answer is what they are sent for, and none is followed by "Finished".
        private static bool Asks(ScopeCommand command) =>
            ScopeCommandResolver.ExpectsTextResponse(command) || command is ScopeCommand.DumpImage or ScopeCommand.QueryWaveformData;

        // ###########################################################################################
        // "Run full test suite": every command a scope's keys, sync and screen picture use, and what it triggers on. A deep capture's
        // own commands are left to "Test deep capture" and their "Try it": they move the waveform reader and the memory, which only a
        // whole capture puts back in order (DeepMemoryReader).
        // ###########################################################################################
        private static readonly IReadOnlyList<ScopeCommandPalette> FullCommandPaletteExecutionOrder =
            new[]
            {
                ScopeCommandPalette.Identify,
                ScopeCommandPalette.DrainErrorQueue,
                ScopeCommandPalette.OperationComplete,
                ScopeCommandPalette.ClearStatistics,
                ScopeCommandPalette.QueryActiveTrigger,
                ScopeCommandPalette.Stop,
                ScopeCommandPalette.Single,
                ScopeCommandPalette.ForceTrigger,
                ScopeCommandPalette.Run,
                ScopeCommandPalette.QueryTriggerMode,
                ScopeCommandPalette.QueryTriggerLevel,
                ScopeCommandPalette.SetTriggerLevel,

                // What it triggers on read first, so that the trigger types set after it can be put back as found (TabOscilloscope's
                // ExecuteTriggerTypesAsync, which runs the six together).
                ScopeCommandPalette.QueryTriggerEdge,
                ScopeCommandPalette.QueryPulseTrigger,
                ScopeCommandPalette.QueryPulseWidthLonger,
                ScopeCommandPalette.QueryPulseWidthShorter,
                ScopeCommandPalette.QueryPulseTriggerLevel,
                ScopeCommandPalette.SetPulseTriggerLevel,
                ScopeCommandPalette.TriggerRisingEdge,
                ScopeCommandPalette.TriggerFallingEdge,
                ScopeCommandPalette.TriggerHighPulseLonger,
                ScopeCommandPalette.TriggerHighPulseShorter,
                ScopeCommandPalette.TriggerLowPulseLonger,
                ScopeCommandPalette.TriggerLowPulseShorter,

                ScopeCommandPalette.QueryTimeDiv,
                ScopeCommandPalette.SetTimeDiv,
                ScopeCommandPalette.QueryVoltsDiv,
                ScopeCommandPalette.SetVoltsDiv,
                ScopeCommandPalette.DumpImage
            };

        // ###########################################################################################
        // Returns the ordered command list for a named scope command palette.
        // ###########################################################################################
        public static IReadOnlyList<ScopeCommand> GetCommands(ScopeCommandPalette palette)
        {
            if (CommandPalettes.TryGetValue(palette, out var commands))
            {
                return commands;
            }

            throw new ArgumentOutOfRangeException(nameof(palette), palette, "Unknown scope command palette");
        }

        // ###########################################################################################
        // Whether "Run full test suite" may do without `palette`'s command: only a deep capture forces a trigger, and no model published
        // before CRT 4.1 says how - nor what it triggers on (ScopeTriggerTypes, 2026-12-04). A deep capture's own commands are not in the
        // suite at all (FullCommandPaletteExecutionOrder) - "Test deep capture" says which it lacks (DeepCaptureCommands.Problem).
        // ###########################################################################################
        public static bool IsOptional(ScopeCommandPalette palette)
        {
            ScopeCommand command = ScopeCommandPaletteDefinitions.GetCommands(palette)[0];

            return command == ScopeCommand.ForceTrigger || ScopeTriggerTypes.All.Contains(command);
        }

        // ###########################################################################################
        // Whether "Run full test suite" passes `palette` over on this model: one it may do without, and has no command for - or no
        // command for the reading its value is taken from (ScopeTriggerTypes.ReadFor: the suite sets what the scope has).
        // ###########################################################################################
        public static bool IsPassedOver(ScopeCommandPalette palette, OscilloscopeEntry model)
        {
            if (!ScopeCommandPaletteDefinitions.IsOptional(palette))
            {
                return false;
            }

            ScopeCommand command = ScopeCommandPaletteDefinitions.GetCommands(palette)[0];

            return string.IsNullOrWhiteSpace(ScopeCommandResolver.GetCommandText(model, command))
                || (ScopeTriggerTypes.ReadFor(command) is ScopeCommand read && string.IsNullOrWhiteSpace(ScopeCommandResolver.GetCommandText(model, read)));
        }

        // The palette of `command` - the one that sends it first.
        public static ScopeCommandPalette PaletteOf(ScopeCommand command) =>
            Enum.Parse<ScopeCommandPalette>(command.ToString());

        // ###########################################################################################
        // Returns the standard execution order for the full oscilloscope command run.
        // ###########################################################################################
        public static IReadOnlyList<ScopeCommandPalette> GetFullCommandPaletteExecutionOrder()
        {
            return FullCommandPaletteExecutionOrder;
        }
    }
}
