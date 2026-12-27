using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // What one Try it came to: whether the scope took the command, and what to say beside it.
    public sealed record ScopeTrialOutcome(bool Worked, string Reply);

    // ###########################################################################################
    // "TRY IT" - ONE COMMAND OF A MODEL BEING EDITED, SENT TO THE SCOPE CONNECTED (CRT 4.0 step 5 -
    // the plan: "edit each command with Try it ... that shows the scope's reply"). It takes the
    // model as the editor holds it, so the command tried is the one typed, and says in plain words
    // what came back:
    //
    //   - a QUERY: the scope's answer (the serial number in an Identify answer masked, as the
    //     output pane masks it); a query for a number says the number as CRT read it, or that it
    //     is none CRT can read - the keyboard steps would do nothing with it;
    //   - a command that ANSWERS NOTHING (Stop, Single, Run, Clear statistics): sent, then the
    //     model's own "Finished" and "Last error" asked, as the palettes do - an error the scope
    //     kept (an answer starting with a number other than 0, SCPI's way) means it did not take it;
    //   - a SET command: the value is the one the scope HAS, read with the model's matching Read
    //     command first and set back - so trying it changes nothing on the scope, and works only
    //     once the Read command does;
    //   - a TRIGGER TYPE (ScopeTriggerTypes): what the scope triggers on read first, then the type
    //     sent - a pulse at the width the scope has for it - then the trigger put back as found;
    //   - a deep capture's SET-BACK command (the memory depth, the sweep, channel 1's offset, the
    //     waveform reader's channel, mode, format and range): the scope's own answer read and set again;
    //   - a command setting the WAVEFORM READER to what a capture reads: its setting read, the command
    //     sent, the setting read again and said, then set back as found;
    //   - a trigger's "ON CHANNEL 1": only where it is on channel 1 already, as nothing sets it back;
    //   - the WAVEFORM'S POINTS: how many came back;
    //   - a value of SEVERAL COMMANDS, separated by ";": each sent on its own (ScopeFormatting.SplitCommands);
    //   - the SCREEN PICTURE: how much came back, and whether it is a picture CRT can read.
    //
    // A scope that does not answer in time throws, as every scope call does: the session's own
    // handling drops the connection, since nobody knows what the scope will send next. The tab
    // says so beside the command.
    // ###########################################################################################
    public static class ScopeCommandTrial
    {
        public const string NoCommand = "Type the command first.";

        public static async Task<ScopeTrialOutcome> TryAsync(
            IScopeClient client,
            MainDocument.OscilloscopeRow model,
            ScopeCommand command,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(client);
            ArgumentNullException.ThrowIfNull(model);
            ArgumentNullException.ThrowIfNull(log);

            OscilloscopeEntry entry = OscilloscopeEntry.From(model);
            string text = ScopeCommandResolver.GetCommandText(entry, command).Trim();

            if (text.Length == 0)
            {
                return new ScopeTrialOutcome(false, ScopeCommandTrial.NoCommand);
            }

            // Every exchange written to the output as it goes - and the scope's answers read as the model's family reads them
            // (WaveformFamily.Read): said as the scope gave them, taken as CRT reads them.
            var trial = new Trial(new Logged(client, log, entry.Identify.Trim()), ScopeCommands.Of(entry));

            switch (command)
            {
                case ScopeCommand.SetTriggerLevel:
                    return await ScopeCommandTrial.TrySetAsync(trial, entry, text, command, ScopeCommand.QueryTriggerLevel, ScopeFormatting.FormatVoltage, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetTimeDiv:
                    return await ScopeCommandTrial.TrySetAsync(trial, entry, text, command, ScopeCommand.QueryTimeDiv, ScopeFormatting.FormatTime, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetVoltsDiv:
                    return await ScopeCommandTrial.TrySetAsync(trial, entry, text, command, ScopeCommand.QueryVoltsDiv, ScopeFormatting.FormatVoltage, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetPulseTriggerLevel:
                    return await ScopeCommandTrial.TrySetAsync(trial, entry, text, command, ScopeCommand.QueryPulseTriggerLevel, ScopeFormatting.FormatVoltage, cancellationToken).ConfigureAwait(false);

                case var type when ScopeTriggerTypes.Setting.Contains(type):
                    return await ScopeCommandTrial.TryTriggerTypeAsync(trial, entry, type, text, cancellationToken).ConfigureAwait(false);

                case var set when ScopeCommandTrial.SetBackBy(set) is ScopeCommand read:
                    return await ScopeCommandTrial.TrySetAnswerAsync(trial, entry, text, set, read, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.WaveformFromScreen or ScopeCommand.WaveformFromMemory when ScopeCommandTrial.HasNoWaveformMode(trial.Commands):
                    return await ScopeCommandTrial.TryWithoutModeAsync(trial, entry, text, command, cancellationToken).ConfigureAwait(false);

                case var fixedOne when ScopeCommandTrial.PutBackBy(fixedOne) is (ScopeCommand reading, ScopeCommand setBack):
                    return await ScopeCommandTrial.TryFixedAsync(trial, entry, text, reading, setBack, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.EdgeTriggerOnChannel1:
                    return await ScopeCommandTrial.TryTriggerChannelAsync(trial, entry, text, ScopeCommand.QueryEdgeTriggerSource, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.PulseTriggerOnChannel1:
                    return await ScopeCommandTrial.TryTriggerChannelAsync(trial, entry, text, ScopeCommand.QueryPulseTriggerSource, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.DumpImage:
                    return ScopeCommandTrial.DescribePicture(await trial.Scope.QueryBinaryBlockAsync(text, cancellationToken).ConfigureAwait(false));

                case ScopeCommand.QueryWaveformData:
                    byte[]? points = await trial.Commands.PointsAsync(trial.Scope, cancellationToken).ConfigureAwait(false);
                    return points is { Length: > 0 }
                        ? new ScopeTrialOutcome(true, $"{points.Length.ToString("N0", CultureInfo.InvariantCulture)} points came back.")
                        : new ScopeTrialOutcome(false, $"{trial.Scope.LastBlockBytes.ToString("N0", CultureInfo.InvariantCulture)} bytes came back, but no points CRT can read.");
            }

            if (!ScopeCommandResolver.ExpectsTextResponse(command))
            {
                await ScopeCommandTrial.SendAllAsync(trial.Scope, text, cancellationToken).ConfigureAwait(false);

                return await ScopeCommandTrial.AfterSendingAsync(trial, entry, "Sent.", cancellationToken).ConfigureAwait(false);
            }

            (string reply, string taken) = await trial.AskAsync(command, cancellationToken).ConfigureAwait(false);

            if (reply.Length == 0)
            {
                return new ScopeTrialOutcome(false, "The scope answered with an empty line.");
            }

            switch (command)
            {
                case ScopeCommand.QueryTriggerLevel:
                case ScopeCommand.QueryVoltsDiv:
                    return ScopeCommandTrial.ReadNumber(reply, taken, ScopeFormatting.FormatVoltage);

                case ScopeCommand.QueryTimeDiv:
                case ScopeCommand.QueryPulseWidthLonger:
                case ScopeCommand.QueryPulseWidthShorter:
                    return ScopeCommandTrial.ReadNumber(reply, taken, ScopeFormatting.FormatTime);

                case ScopeCommand.QueryPulseTriggerLevel:
                case ScopeCommand.QueryChannelOffset:
                    return ScopeCommandTrial.ReadNumber(reply, taken, ScopeFormatting.FormatVoltage);

                case ScopeCommand.QueryTimeOffset:
                    return ScopeCommandTrial.ReadNumber(reply, taken, ScopeFormatting.FormatTime);

                case ScopeCommand.QueryMemoryDepth:
                    return double.TryParse(taken, NumberStyles.Float, CultureInfo.InvariantCulture, out double depth) && depth is >= 1 and < 1e12
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {VirtualScopeWording.DepthText((long)Math.Round(depth))}")
                        : new ScopeTrialOutcome(true, $"{reply} - no number of points, as when the scope picks its depth by itself");

                case ScopeCommand.QuerySampleRate:
                    return double.TryParse(taken, NumberStyles.Float, CultureInfo.InvariantCulture, out double rate) && rate > 0
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {VirtualScopeWording.SampleRateText(rate)}")
                        : new ScopeTrialOutcome(false, $"The scope answered \"{reply}\", which is no sample rate CRT can read.");

                case ScopeCommand.QueryWaveformStart:
                case ScopeCommand.QueryWaveformStop:
                    return ScopeCommandTrial.ReadNumber(reply, taken, value => $"point {value.ToString("N0", CultureInfo.InvariantCulture)}");

                case ScopeCommand.QueryCounterValue:
                    return ScopeCommandTrial.ReadNumber(reply, taken, value => $"{value.ToString("0.###", CultureInfo.InvariantCulture)} Hz");

                case ScopeCommand.QueryChannelShown:
                    return taken.ToUpperInvariant() switch
                    {
                        "1" or "ON" => new ScopeTrialOutcome(true, $"{reply} - read as on"),
                        "0" or "OFF" => new ScopeTrialOutcome(true, $"{reply} - read as off"),
                        _ => new ScopeTrialOutcome(false, $"The scope answered \"{reply}\" - CRT reads 1, ON, 0 or OFF."),
                    };

                case ScopeCommand.QueryWaveformPreamble:
                    return WaveformPreamble.TryParse(taken) is { } scale
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {scale.Points.ToString("N0", CultureInfo.InvariantCulture)} points")
                        : new ScopeTrialOutcome(
                            false, $"The scope answered \"{reply}\", which is not how {trial.Commands.Family.Makers} say their points' scale - CRT cannot read it.");

                case ScopeCommand.QueryTriggerEdge:
                case ScopeCommand.QueryPulseTrigger:
                    return new ScopeTrialOutcome(true, $"{reply} - {ScopeTriggerTypes.ReadingOf(command, taken)}");

                case ScopeCommand.DrainErrorQueue:
                    return new ScopeTrialOutcome(true, ScopeCommandTrial.IsAnError(taken)
                        ? $"{reply} - an error the scope kept from before"
                        : reply);

                case ScopeCommand.Identify:
                    return new ScopeTrialOutcome(true, ScopeFormatting.MaskIdentifyResponseSerial(reply));

                default:
                    return new ScopeTrialOutcome(true, reply);
            }
        }

        // ###########################################################################################
        // Whether an answer of "Last error" names an error: SCPI's error queue answers a number, then
        // a comma and the words - 0 (or +0) when there is none.
        // ###########################################################################################
        public static bool IsAnError(string reply)
        {
            string head = (reply ?? string.Empty).Split(',')[0].Trim();

            return int.TryParse(head, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int code) && code != 0;
        }

        private static async Task<ScopeTrialOutcome> TrySetAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand setCommand,
            ScopeCommand readCommand,
            Func<double, string> format,
            CancellationToken cancellationToken)
        {
            string readLabel = ScopeModelFields.Of(readCommand).Label;

            if (!trial.Commands.Has(readCommand))
            {
                return new ScopeTrialOutcome(false, $"Fill in \"{readLabel}\" first - CRT sets the value the scope already has, so trying this changes nothing.");
            }

            (string reply, string taken) = await trial.AskAsync(readCommand, cancellationToken).ConfigureAwait(false);

            if (!double.TryParse(taken, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            {
                return new ScopeTrialOutcome(false, $"\"{readLabel}\" answered \"{reply}\", which is no number CRT can read - make that one work first.");
            }

            string set = trial.Fill(text, setCommand, ScopeFormatting.FormatScpiNumber(value));

            await ScopeCommandTrial.SendAllAsync(trial.Scope, set, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(
                trial,
                entry,
                $"Sent {set} - {format(value)}, the value the scope had.",
                cancellationToken).ConfigureAwait(false);
        }

        // ###########################################################################################
        // A TRIGGER TYPE TRIED, AND THE TRIGGER PUT BACK AS IT WAS FOUND (owner request, 2026-12-04; ScopeTriggerTypes): what the scope
        // triggers on read first with the model's readings - nothing is sent when CRT could not set it again: another kind of trigger, an
        // answer it cannot read, a reading or a type the model lacks - then the type tried, a pulse at the width the scope has for it, then
        // the one found. Whether the scope took the type is its "Last error" after it; the one put back says its own.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryTriggerTypeAsync(
            Trial trial,
            OscilloscopeEntry entry,
            ScopeCommand type,
            string text,
            CancellationToken cancellationToken)
        {
            // The answer as CRT reads it - null for a reading the model lacks.
            async Task<string?> AskAsync(ScopeCommand read) =>
                trial.Commands.Has(read) ? (await trial.AskAsync(read, cancellationToken).ConfigureAwait(false)).Taken : null;

            string FillIn(ScopeCommand missing) =>
                $"Fill in \"{ScopeModelFields.Of(missing).Label}\" first - CRT puts the trigger back as it finds it, so trying this changes nothing.";

            if (await AskAsync(ScopeCommand.QueryTriggerMode) is not string mode)
            {
                return new ScopeTrialOutcome(false, FillIn(ScopeCommand.QueryTriggerMode));
            }

            string? edge = null;
            string? pulse = null;
            string? width = null;

            if (ScopeTriggerTypes.IsEdgeMode(mode))
            {
                edge = await AskAsync(ScopeCommand.QueryTriggerEdge);
                if (edge is null)
                {
                    return new ScopeTrialOutcome(false, FillIn(ScopeCommand.QueryTriggerEdge));
                }
            }
            else if (ScopeTriggerTypes.IsPulseMode(mode))
            {
                pulse = await AskAsync(ScopeCommand.QueryPulseTrigger);
                if (pulse is null)
                {
                    return new ScopeTrialOutcome(false, FillIn(ScopeCommand.QueryPulseTrigger));
                }

                if (RigolPulseWhen.Read(pulse) is (_, bool longer))
                {
                    ScopeCommand widthRead = longer ? ScopeCommand.QueryPulseWidthLonger : ScopeCommand.QueryPulseWidthShorter;
                    width = await AskAsync(widthRead);
                    if (width is null)
                    {
                        return new ScopeTrialOutcome(false, FillIn(widthRead));
                    }
                }
            }

            bool foundLonger = RigolPulseWhen.Read(pulse ?? string.Empty) is (_, true);
            if (ScopeTriggerTypes.Read(mode, edge, pulse, foundLonger ? width : null, foundLonger ? null : width) is not ScopeTrigger found)
            {
                return new ScopeTrialOutcome(
                    false,
                    $"The scope triggers on \"{string.Join(" ", new[] { mode, edge ?? pulse ?? string.Empty }.Where(word => word.Length > 0))}\", which CRT " +
                    "cannot set again - set it to trigger on a rising edge, and try again: CRT puts the trigger back as it finds it.");
            }

            string putBack = ScopeCommandResolver.GetCommandText(entry, ScopeTriggerTypes.CommandOf(found)).Trim();
            if (putBack.Length == 0)
            {
                return new ScopeTrialOutcome(false, FillIn(ScopeTriggerTypes.CommandOf(found)));
            }

            // A type that names its channel moves the trigger to channel 1 with it, and puts it back there (ScopeTriggerTypes.MovesChannel).
            if (ScopeTriggerTypes.MovesChannel(trial.Commands, [type], found))
            {
                ScopeCommand source = ScopeTriggerTypes.SourceOf(found);

                if (!trial.Commands.Has(source))
                {
                    return new ScopeTrialOutcome(false, ScopeCommandTrial.SourceNeeded(source));
                }

                (string channel, string channelTaken) = await trial.AskAsync(source, cancellationToken).ConfigureAwait(false);

                if (!ScopeCommandTrial.IsChannel1(channelTaken))
                {
                    return new ScopeTrialOutcome(false, ScopeCommandTrial.NotOnChannel1(channel));
                }
            }

            // A pulse at the width the scope has for it.
            string sent = text;
            if (ScopeTriggerTypes.ReadFor(type) is ScopeCommand typeWidth)
            {
                double? seconds = found.Pulse is { } same && ScopeTriggerTypes.ReadFor(ScopeTriggerTypes.CommandOf(found)) == typeWidth
                    ? same.Seconds
                    : null;

                if (seconds is null)
                {
                    if (await AskAsync(typeWidth) is not string answer)
                    {
                        return new ScopeTrialOutcome(false, FillIn(typeWidth));
                    }

                    if (!double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double read) || !double.IsFinite(read) || read <= 0)
                    {
                        return new ScopeTrialOutcome(
                            false,
                            $"\"{ScopeModelFields.Of(typeWidth).Label}\" answered \"{answer}\", which is no width CRT can read - some scopes say one only " +
                            "while they trigger on a pulse. Set it to trigger on one, and try again - or make that one work first.");
                    }

                    seconds = read;
                }

                sent = trial.Fill(text, type, ScopeFormatting.FormatScpiNumber(seconds.Value));
            }

            await ScopeCommandTrial.SendAllAsync(trial.Scope, sent, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome tried = await ScopeCommandTrial.AfterSendingAsync(trial, entry, $"Sent {sent}.", cancellationToken).ConfigureAwait(false);

            string back = found.Pulse is { } pulseFound
                ? trial.Fill(putBack, ScopeTriggerTypes.CommandOf(found), ScopeFormatting.FormatScpiNumber(pulseFound.Seconds))
                : putBack;
            await ScopeCommandTrial.SendAllAsync(trial.Scope, back, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome restored = await ScopeCommandTrial.AfterSendingAsync(
                trial, entry, $"Put back as found: {found.Words}.", cancellationToken).ConfigureAwait(false);

            return new ScopeTrialOutcome(tried.Worked && restored.Worked, $"{tried.Reply} {restored.Reply}");
        }

        // ###########################################################################################
        // The reading a deep capture's set-back command takes its value from - the scope's own answer, set again as it was, so trying it
        // changes nothing (owner request, 2026-12-04). Null for any other command.
        // ###########################################################################################
        internal static ScopeCommand? SetBackBy(ScopeCommand command) => command switch
        {
            ScopeCommand.SetMemoryDepth => ScopeCommand.QueryMemoryDepth,
            ScopeCommand.SetTriggerSweep => ScopeCommand.QueryTriggerSweep,
            ScopeCommand.SetChannelOffset => ScopeCommand.QueryChannelOffset,
            ScopeCommand.SetWaveformSource => ScopeCommand.QueryWaveformSource,
            ScopeCommand.SetWaveformMode => ScopeCommand.QueryWaveformMode,
            ScopeCommand.SetWaveformFormat => ScopeCommand.QueryWaveformFormat,
            ScopeCommand.SetWaveformStart => ScopeCommand.QueryWaveformStart,
            ScopeCommand.SetWaveformStop => ScopeCommand.QueryWaveformStop,
            _ => null,
        };

        // ###########################################################################################
        // A command setting the waveform reader to what a capture reads - its reading, and the command setting it back as found. Null for
        // any other command.
        // ###########################################################################################
        internal static (ScopeCommand Read, ScopeCommand SetBack)? PutBackBy(ScopeCommand command) => command switch
        {
            ScopeCommand.WaveformFromChannel1 => (ScopeCommand.QueryWaveformSource, ScopeCommand.SetWaveformSource),
            ScopeCommand.WaveformFromScreen or ScopeCommand.WaveformFromMemory => (ScopeCommand.QueryWaveformMode, ScopeCommand.SetWaveformMode),
            ScopeCommand.WaveformAsBytes => (ScopeCommand.QueryWaveformFormat, ScopeCommand.SetWaveformFormat),
            _ => null,
        };

        // ###########################################################################################
        // Whether the model's scopes have no mode of the waveform reader to ask and set back (the RTA4000: WaveformFamily.Required) - and
        // the model names none. Filled in all the same, they are used.
        // ###########################################################################################
        internal static bool HasNoWaveformMode(ScopeCommands commands)
        {
            ArgumentNullException.ThrowIfNull(commands);

            return !commands.Has(ScopeCommand.QueryWaveformMode)
                   && !commands.Has(ScopeCommand.SetWaveformMode)
                   && !commands.Family.Required.Contains(ScopeCommand.QueryWaveformMode);
        }

        // ###########################################################################################
        // "Waveform from the screen" and "Waveform from the memory" tried on such a scope (code review, 2026-12-20: "Try it" asked for a
        // reading and a command these scopes do not have, so neither could ever be tried): the command sent, then the screen's points
        // chosen - which is how a deep capture leaves such a reader too (DeepMemoryReader.RangeAndModeAsync) - and said so, as what it was
        // found with cannot be asked.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryWithoutModeAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand command,
            CancellationToken cancellationToken)
        {
            string screen = trial.Commands[ScopeCommand.WaveformFromScreen];

            if (screen.Length == 0)
            {
                return new ScopeTrialOutcome(
                    false, $"Fill in \"{ScopeModelFields.Of(ScopeCommand.WaveformFromScreen).Label}\" first - CRT goes back to the screen's points after trying this.");
            }

            await ScopeCommandTrial.SendAllAsync(trial.Scope, text, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome tried = await ScopeCommandTrial.AfterSendingAsync(trial, entry, $"Sent {text}.", cancellationToken).ConfigureAwait(false);

            if (command == ScopeCommand.WaveformFromScreen)
            {
                return tried;
            }

            await ScopeCommandTrial.SendAllAsync(trial.Scope, screen, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome back = await ScopeCommandTrial.AfterSendingAsync(
                trial, entry, $"Set to the screen's points again: {screen}.", cancellationToken).ConfigureAwait(false);

            return new ScopeTrialOutcome(tried.Worked && back.Worked, $"{tried.Reply} {back.Reply}");
        }

        // A set-back command tried: the scope's own answer read, and set again.
        private static async Task<ScopeTrialOutcome> TrySetAnswerAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand setCommand,
            ScopeCommand readCommand,
            CancellationToken cancellationToken)
        {
            string readLabel = ScopeModelFields.Of(readCommand).Label;

            if (!trial.Commands.Has(readCommand))
            {
                return new ScopeTrialOutcome(false, $"Fill in \"{readLabel}\" first - CRT sets the value the scope already has, so trying this changes nothing.");
            }

            (string reply, string taken) = await trial.AskAsync(readCommand, cancellationToken).ConfigureAwait(false);

            if (reply.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"\"{readLabel}\" answered with an empty line - make that one work first.");
            }

            string set = trial.Commands.FillBack(text, setCommand, taken);

            await ScopeCommandTrial.SendAllAsync(trial.Scope, set, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(trial, entry, $"Sent {set} - the value the scope had.", cancellationToken).ConfigureAwait(false);
        }

        // ###########################################################################################
        // A command setting the waveform reader tried, and the reader put back: its setting read first, the command sent and the setting read
        // again - said - then set back as it was found. Nothing is sent without the reading and the command setting it back. A READ RANGE THE
        // COMMAND SETS TOO is read first and set back with it (Rigol's DHO and Siglent's "Waveform from the memory" start at the first
        // point; code review, 2026-12-23) - before the setting itself, as a deep capture puts it back while the reader is at the memory -
        // and nothing is sent without its commands either.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryFixedAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            ScopeCommand setBackCommand,
            CancellationToken cancellationToken)
        {

            List<(ScopeCommand Read, ScopeCommand SetBack)> ranges = RangeSettings
                .Where(range => ScopeCommandTrial.AlsoSets(trial.Commands, text, range.SetBack)).ToList();

            foreach (ScopeCommand needed in ranges.SelectMany(range => new[] { range.Read, range.SetBack }).Prepend(setBackCommand).Prepend(readCommand))
            {
                if (!trial.Commands.Has(needed))
                {
                    return new ScopeTrialOutcome(
                        false, $"Fill in \"{ScopeModelFields.Of(needed).Label}\" first - CRT puts the setting back as it finds it, so trying this changes nothing.");
                }
            }

            (string found, string foundTaken) = await trial.AskAsync(readCommand, cancellationToken).ConfigureAwait(false);

            if (found.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"\"{ScopeModelFields.Of(readCommand).Label}\" answered with an empty line - make that one work first.");
            }

            // A "{0}" is how many points of its memory the scope is asked for (ScopeCommands.WaveformFromMemory): tried with as many as
            // it sends now, so that number stays as it is.
            string sent = text;

            if (text.Contains("{0}", StringComparison.Ordinal))
            {
                if (!trial.Commands.Has(ScopeCommand.QueryWaveformStop))
                {
                    return new ScopeTrialOutcome(
                        false,
                        $"Fill in \"{ScopeModelFields.Of(ScopeCommand.QueryWaveformStop).Label}\" first - CRT tries this with the number of points the scope sends now.");
                }

                string points = (await trial.AskAsync(ScopeCommand.QueryWaveformStop, cancellationToken).ConfigureAwait(false)).Taken;
                sent = text.Replace("{0}", points, StringComparison.Ordinal);
            }

            var rangeBack = new List<string>();

            foreach ((ScopeCommand read, ScopeCommand set) in ranges)
            {
                (_, string point) = await trial.AskAsync(read, cancellationToken).ConfigureAwait(false);

                if (point.Length == 0)
                {
                    return new ScopeTrialOutcome(false, $"\"{ScopeModelFields.Of(read).Label}\" answered with an empty line - make that one work first.");
                }

                rangeBack.Add(trial.Commands.FillBack(trial.Commands[set], set, point));
            }

            await ScopeCommandTrial.SendAllAsync(trial.Scope, sent, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome tried = await ScopeCommandTrial.AfterSendingAsync(trial, entry, $"Sent {sent}.", cancellationToken).ConfigureAwait(false);
            (string now, _) = await trial.AskAsync(readCommand, cancellationToken).ConfigureAwait(false);

            foreach (string range in rangeBack)
            {
                await ScopeCommandTrial.SendAllAsync(trial.Scope, range, cancellationToken).ConfigureAwait(false);
            }

            string back = trial.Commands.FillBack(trial.Commands[setBackCommand], setBackCommand, foundTaken);
            await ScopeCommandTrial.SendAllAsync(trial.Scope, back, cancellationToken).ConfigureAwait(false);
            string andTheRange = rangeBack.Count > 0 ? $", with {string.Join(" and ", rangeBack)}" : string.Empty;
            ScopeTrialOutcome restored = await ScopeCommandTrial.AfterSendingAsync(
                trial, entry, $"Put back as found: {found}{andTheRange}.", cancellationToken).ConfigureAwait(false);

            return new ScopeTrialOutcome(tried.Worked && restored.Worked, $"{tried.Reply} It then read \"{now}\". {restored.Reply}");
        }

        // The waveform reader's read range: each end's reading, and the command setting it.
        private static readonly (ScopeCommand Read, ScopeCommand SetBack)[] RangeSettings =
        [
            (ScopeCommand.QueryWaveformStart, ScopeCommand.SetWaveformStart),
            (ScopeCommand.QueryWaveformStop, ScopeCommand.SetWaveformStop),
        ];

        // Whether a command of `text` sets what the model's `set` sets, whatever the value - or, where the model has none yet, what its
        // makers' own does (code review, 2026-12-23: with it left out, the range moved and was said to be put back).
        private static bool AlsoSets(ScopeCommands commands, string text, ScopeCommand set)
        {
            static string HeaderOf(string command) => command.Trim().Split(' ', 2)[0];

            string sets = commands.Has(set) ? commands[set] : commands.Family.Commands.GetValueOrDefault(set, string.Empty);

            return sets.Length > 0
                && ScopeFormatting.SplitCommands(text).Any(part => string.Equals(HeaderOf(part), HeaderOf(sets), StringComparison.OrdinalIgnoreCase));
        }

        // ###########################################################################################
        // A trigger's "on channel 1" tried only where it looks at channel 1 already - there is no command setting it back to another, so
        // trying it elsewhere would change the scope.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryTriggerChannelAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            CancellationToken cancellationToken)
        {
            if (!trial.Commands.Has(readCommand))
            {
                return new ScopeTrialOutcome(false, ScopeCommandTrial.SourceNeeded(readCommand));
            }

            (string found, string taken) = await trial.AskAsync(readCommand, cancellationToken).ConfigureAwait(false);

            if (!ScopeCommandTrial.IsChannel1(taken))
            {
                return new ScopeTrialOutcome(false, ScopeCommandTrial.NotOnChannel1(found));
            }

            await ScopeCommandTrial.SendAllAsync(trial.Scope, text, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(trial, entry, $"Sent {text} - it was on channel 1 already.", cancellationToken).ConfigureAwait(false);
        }

        private static string SourceNeeded(ScopeCommand read) =>
            $"Fill in \"{ScopeModelFields.Of(read).Label}\" first - CRT tries this only where the trigger is on channel 1 already.";

        private static string NotOnChannel1(string found) =>
            $"The trigger looks at \"{found}\" - CRT would move it to channel 1 and could not put it back. Set it to channel 1 on the scope, and try again.";

        // Channel 1 as Rigol's answers say it: "CHAN1", "CHANNEL1" - which every family's reading of a channel is turned into.
        internal static bool IsChannel1(string answer)
        {
            string trimmed = answer.Trim();
            return trimmed.StartsWith("CHAN", StringComparison.OrdinalIgnoreCase) && trimmed.EndsWith('1');
        }

        // Each command of a value on its own (ScopeFormatting.SplitCommands), as it is sent.
        private static async Task SendAllAsync(IScopeClient scope, string text, CancellationToken cancellationToken)
        {
            foreach (string command in ScopeFormatting.SplitCommands(text))
            {
                await scope.SendAsync(command, cancellationToken).ConfigureAwait(false);
            }
        }

        // The model's "Finished" and "Last error" after a command that answers nothing - each only
        // when the model has it.
        private static async Task<ScopeTrialOutcome> AfterSendingAsync(
            Trial trial,
            OscilloscopeEntry entry,
            string sent,
            CancellationToken cancellationToken)
        {
            string finishedText = entry.OperationComplete.Trim();
            string errorText = entry.DrainErrorQueue.Trim();
            string said = sent;

            if (finishedText.Length > 0)
            {
                string finished = (await trial.AskAsync(ScopeCommand.OperationComplete, cancellationToken).ConfigureAwait(false)).Reply;
                said += $" Finished: {finished}.";
            }

            if (errorText.Length == 0)
            {
                return new ScopeTrialOutcome(true, said);
            }

            (string error, string errorTaken) = await trial.AskAsync(ScopeCommand.DrainErrorQueue, cancellationToken).ConfigureAwait(false);

            return ScopeCommandTrial.IsAnError(errorTaken)
                ? new ScopeTrialOutcome(false, $"{said} But the scope says: {error}")
                : new ScopeTrialOutcome(true, $"{said} Last error: {error}");
        }

        private static ScopeTrialOutcome ReadNumber(string reply, string taken, Func<double, string> format) =>
            double.TryParse(taken, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                ? new ScopeTrialOutcome(true, $"{reply} - read as {format(value)}")
                : new ScopeTrialOutcome(false, $"The scope answered \"{reply}\", which is no number CRT can read.");

        // ###########################################################################################
        // One "Try it": the scope's connection, every exchange written to the output, and the model's commands - a question asked by the
        // model's command for it, answered as the scope said it (`Reply`, what is shown) and as CRT reads it (`Taken` -
        // WaveformFamily.Read), and a command filled with a value as the scope takes it (WaveformFamily.Write).
        // ###########################################################################################
        private sealed record Trial(Logged Scope, ScopeCommands Commands)
        {
            public async Task<(string Reply, string Taken)> AskAsync(ScopeCommand query, CancellationToken cancellationToken)
            {
                this.Scope.LastAnswer = string.Empty;

                string taken = await this.Commands.AskAsync(this.Scope, query, cancellationToken).ConfigureAwait(false);

                return (this.Scope.LastAnswer, taken);
            }

            // `text` - the command as typed, of the model's `set` - with `value` as CRT says it.
            public string Fill(string text, ScopeCommand set, string value) => ScopeFormatting.FillText(text, this.Commands.Family.Write(set, value));
        }

        // The scope's connection, each exchange written to `log` as it goes - the serial number in an answer to `identify` masked.
        private sealed class Logged(IScopeClient client, Action<string> log, string identify) : IScopeClient
        {
            // What the scope answered last, as it said it - a block of bytes as how many.
            public string LastAnswer { get; set; } = string.Empty;

            public int LastBlockBytes { get; private set; }

            public async Task SendAsync(string commandText, CancellationToken cancellationToken)
            {
                log($"SCPI >> {commandText}");
                await client.SendAsync(commandText, cancellationToken).ConfigureAwait(false);
            }

            public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
            {
                log($"SCPI >> {commandText}");

                string reply = (await client.QueryLineAsync(commandText, cancellationToken).ConfigureAwait(false) ?? string.Empty).Trim();

                log($"SCPI << {(identify.Length > 0 && string.Equals(commandText.Trim(), identify, StringComparison.Ordinal) ? ScopeFormatting.MaskIdentifyResponseSerial(reply) : reply)}");
                this.LastAnswer = this.LastAnswer.Length == 0 ? reply : this.LastAnswer + "; " + reply;
                return reply;
            }

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
                this.BlockAsync(commandText, () => client.QueryBinaryBlockAsync(commandText, cancellationToken));

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
                this.BlockAsync(commandText, () => client.QueryBinaryBlockAsync(commandText, bytesOf, cancellationToken));

            private async Task<byte[]> BlockAsync(string commandText, Func<Task<byte[]>> ask)
            {
                log($"SCPI >> {commandText}");

                byte[] raw = await ask().ConfigureAwait(false);

                log($"SCPI << <{raw.Length} bytes binary>");
                this.LastBlockBytes = raw.Length;
                this.LastAnswer = this.LastAnswer.Length == 0 ? $"<{raw.Length} bytes binary>" : this.LastAnswer + $"; <{raw.Length} bytes binary>";
                return raw;
            }
        }

        // ###########################################################################################
        // What the screen picture's answer is: its payload (the binary block's header taken off) a
        // BMP, PNG or JPEG - the pictures the capture decodes - with its size where the header says it.
        // The size is read by CRT's one reader of picture headers (ImagePixelSize.FromBytes - code
        // review, 2026-10-29: read here by hand, a JPEG's size was never said).
        // ###########################################################################################
        internal static ScopeTrialOutcome DescribePicture(byte[] raw)
        {
            byte[] payload = ScopePayloadParser.TryExtractBinaryPayload(raw, out byte[] extracted) && extracted.Length > 0 ? extracted : raw;
            string kilobytes = (payload.Length / 1024d).ToString("0.0", CultureInfo.InvariantCulture);

            string? kind = ScopePayloadParser.TryReadBmpMetadata(payload, out _, out _, out _) ? "BMP"
                : WorkbookPdfExporter.IsPngSignature(payload) ? "PNG"
                : payload.Length >= 3 && payload[0] == 0xFF && payload[1] == 0xD8 && payload[2] == 0xFF ? "JPEG"
                : null;

            if (kind is null)
            {
                return new ScopeTrialOutcome(false, $"{kilobytes} KB came back, but not as a picture CRT can read (BMP, PNG or JPEG).");
            }

            return new ScopeTrialOutcome(true, ImagePixelSize.FromBytes(payload) is { } size
                ? $"A {kind} picture of {size.Width}x{size.Height} pixels came back ({kilobytes} KB)."
                : $"A {kind} picture came back ({kilobytes} KB).");
        }
    }
}
