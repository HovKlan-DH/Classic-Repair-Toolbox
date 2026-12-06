using Handlers.DataHandling;
using System;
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

            switch (command)
            {
                case ScopeCommand.SetTriggerLevel:
                    return await ScopeCommandTrial.TrySetAsync(client, entry, text, ScopeCommand.QueryTriggerLevel, ScopeFormatting.FormatVoltage, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetTimeDiv:
                    return await ScopeCommandTrial.TrySetAsync(client, entry, text, ScopeCommand.QueryTimeDiv, ScopeFormatting.FormatTime, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetVoltsDiv:
                    return await ScopeCommandTrial.TrySetAsync(client, entry, text, ScopeCommand.QueryVoltsDiv, ScopeFormatting.FormatVoltage, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.SetPulseTriggerLevel:
                    return await ScopeCommandTrial.TrySetAsync(client, entry, text, ScopeCommand.QueryPulseTriggerLevel, ScopeFormatting.FormatVoltage, log, cancellationToken).ConfigureAwait(false);

                case var type when ScopeTriggerTypes.Setting.Contains(type):
                    return await ScopeCommandTrial.TryTriggerTypeAsync(client, entry, type, text, log, cancellationToken).ConfigureAwait(false);

                case var set when ScopeCommandTrial.SetBackBy(set) is ScopeCommand read:
                    return await ScopeCommandTrial.TrySetAnswerAsync(client, entry, text, read, log, cancellationToken).ConfigureAwait(false);

                case var fixedOne when ScopeCommandTrial.PutBackBy(fixedOne) is (ScopeCommand reading, ScopeCommand setBack):
                    return await ScopeCommandTrial.TryFixedAsync(client, entry, text, reading, setBack, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.EdgeTriggerOnChannel1:
                    return await ScopeCommandTrial.TryTriggerChannelAsync(client, entry, text, ScopeCommand.QueryEdgeTriggerSource, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.PulseTriggerOnChannel1:
                    return await ScopeCommandTrial.TryTriggerChannelAsync(client, entry, text, ScopeCommand.QueryPulseTriggerSource, log, cancellationToken).ConfigureAwait(false);

                case ScopeCommand.DumpImage:
                    log($"SCPI >> {text}");
                    byte[] raw = await client.QueryBinaryBlockAsync(text, cancellationToken).ConfigureAwait(false);
                    log($"SCPI << <{raw.Length} bytes binary>");
                    return ScopeCommandTrial.DescribePicture(raw);

                case ScopeCommand.QueryWaveformData:
                    log($"SCPI >> {text}");
                    byte[] block = await client.QueryBinaryBlockAsync(text, cancellationToken).ConfigureAwait(false);
                    log($"SCPI << <{block.Length} bytes binary>");
                    return ScopePayloadParser.TryExtractBinaryPayload(block, out byte[] points) && points.Length > 0
                        ? new ScopeTrialOutcome(true, $"{points.Length.ToString("N0", CultureInfo.InvariantCulture)} points came back.")
                        : new ScopeTrialOutcome(false, $"{block.Length.ToString("N0", CultureInfo.InvariantCulture)} bytes came back, but no points CRT can read.");
            }

            if (!ScopeCommandResolver.ExpectsTextResponse(command))
            {
                await ScopeCommandTrial.SendAsync(client, text, log, cancellationToken).ConfigureAwait(false);

                return await ScopeCommandTrial.AfterSendingAsync(client, entry, "Sent.", log, cancellationToken).ConfigureAwait(false);
            }

            string reply = await ScopeCommandTrial.QueryAsync(client, text, command, log, cancellationToken).ConfigureAwait(false);

            if (reply.Length == 0)
            {
                return new ScopeTrialOutcome(false, "The scope answered with an empty line.");
            }

            switch (command)
            {
                case ScopeCommand.QueryTriggerLevel:
                case ScopeCommand.QueryVoltsDiv:
                    return ScopeCommandTrial.ReadNumber(reply, ScopeFormatting.FormatVoltage);

                case ScopeCommand.QueryTimeDiv:
                case ScopeCommand.QueryPulseWidthLonger:
                case ScopeCommand.QueryPulseWidthShorter:
                    return ScopeCommandTrial.ReadNumber(reply, ScopeFormatting.FormatTime);

                case ScopeCommand.QueryPulseTriggerLevel:
                case ScopeCommand.QueryChannelOffset:
                    return ScopeCommandTrial.ReadNumber(reply, ScopeFormatting.FormatVoltage);

                case ScopeCommand.QueryTimeOffset:
                    return ScopeCommandTrial.ReadNumber(reply, ScopeFormatting.FormatTime);

                case ScopeCommand.QueryMemoryDepth:
                    return double.TryParse(reply, NumberStyles.Float, CultureInfo.InvariantCulture, out double depth) && depth is >= 1 and < 1e12
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {VirtualScopeWording.DepthText((long)Math.Round(depth))}")
                        : new ScopeTrialOutcome(true, $"{reply} - no number of points, as when the scope picks its depth by itself");

                case ScopeCommand.QuerySampleRate:
                    return double.TryParse(reply, NumberStyles.Float, CultureInfo.InvariantCulture, out double rate) && rate > 0
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {VirtualScopeWording.SampleRateText(rate)}")
                        : new ScopeTrialOutcome(false, $"The scope answered \"{reply}\", which is no sample rate CRT can read.");

                case ScopeCommand.QueryWaveformStart:
                case ScopeCommand.QueryWaveformStop:
                    return ScopeCommandTrial.ReadNumber(reply, value => $"point {value.ToString("N0", CultureInfo.InvariantCulture)}");

                case ScopeCommand.QueryCounterValue:
                    return ScopeCommandTrial.ReadNumber(reply, value => $"{value.ToString("0.###", CultureInfo.InvariantCulture)} Hz");

                case ScopeCommand.QueryChannelShown:
                    return reply.ToUpperInvariant() switch
                    {
                        "1" or "ON" => new ScopeTrialOutcome(true, $"{reply} - read as on"),
                        "0" or "OFF" => new ScopeTrialOutcome(true, $"{reply} - read as off"),
                        _ => new ScopeTrialOutcome(false, $"The scope answered \"{reply}\" - CRT reads 1, ON, 0 or OFF."),
                    };

                case ScopeCommand.QueryWaveformPreamble:
                    return WaveformPreamble.TryParse(reply) is { } scale
                        ? new ScopeTrialOutcome(true, $"{reply} - read as {scale.Points.ToString("N0", CultureInfo.InvariantCulture)} points")
                        : new ScopeTrialOutcome(false, $"The scope answered \"{reply}\", which is not how Rigol's DS and MSO series say their points' scale - CRT cannot read it.");

                case ScopeCommand.QueryTriggerEdge:
                case ScopeCommand.QueryPulseTrigger:
                    return new ScopeTrialOutcome(true, $"{reply} - {ScopeTriggerTypes.ReadingOf(command, reply)}");

                case ScopeCommand.DrainErrorQueue:
                    return new ScopeTrialOutcome(true, ScopeCommandTrial.IsAnError(reply)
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
            IScopeClient client,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            Func<double, string> format,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            string readText = ScopeCommandResolver.GetCommandText(entry, readCommand).Trim();
            string readLabel = ScopeModelFields.Of(readCommand).Label;

            if (readText.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"Fill in \"{readLabel}\" first - CRT sets the value the scope already has, so trying this changes nothing.");
            }

            string reply = await ScopeCommandTrial.QueryAsync(client, readText, readCommand, log, cancellationToken).ConfigureAwait(false);

            if (!double.TryParse(reply, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            {
                return new ScopeTrialOutcome(false, $"\"{readLabel}\" answered \"{reply}\", which is no number CRT can read - make that one work first.");
            }

            string set = ScopeFormatting.FillValue(text, value);

            await ScopeCommandTrial.SendAsync(client, set, log, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(
                client,
                entry,
                $"Sent {set} - {format(value)}, the value the scope had.",
                log,
                cancellationToken).ConfigureAwait(false);
        }

        // ###########################################################################################
        // A TRIGGER TYPE TRIED, AND THE TRIGGER PUT BACK AS IT WAS FOUND (owner request, 2026-12-04; ScopeTriggerTypes): what the scope
        // triggers on read first with the model's readings - nothing is sent when CRT could not set it again: another kind of trigger, an
        // answer it cannot read, a reading or a type the model lacks - then the type tried, a pulse at the width the scope has for it, then
        // the one found. Whether the scope took the type is its "Last error" after it; the one put back says its own.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryTriggerTypeAsync(
            IScopeClient client,
            OscilloscopeEntry entry,
            ScopeCommand type,
            string text,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            async Task<string?> AskAsync(ScopeCommand read)
            {
                string readText = ScopeCommandResolver.GetCommandText(entry, read).Trim();
                return readText.Length == 0 ? null : await ScopeCommandTrial.QueryAsync(client, readText, read, log, cancellationToken).ConfigureAwait(false);
            }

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
                            false, $"\"{ScopeModelFields.Of(typeWidth).Label}\" answered \"{answer}\", which is no width CRT can read - make that one work first.");
                    }

                    seconds = read;
                }

                sent = ScopeFormatting.FillValue(text, seconds.Value);
            }

            await ScopeCommandTrial.SendAsync(client, sent, log, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome tried = await ScopeCommandTrial.AfterSendingAsync(client, entry, $"Sent {sent}.", log, cancellationToken).ConfigureAwait(false);

            string back = found.Pulse is { } pulseFound ? ScopeFormatting.FillValue(putBack, pulseFound.Seconds) : putBack;
            await ScopeCommandTrial.SendAsync(client, back, log, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome restored = await ScopeCommandTrial.AfterSendingAsync(
                client, entry, $"Put back as found: {found.Words}.", log, cancellationToken).ConfigureAwait(false);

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

        // A set-back command tried: the scope's own answer read, and set again.
        private static async Task<ScopeTrialOutcome> TrySetAnswerAsync(
            IScopeClient client,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            string readText = ScopeCommandResolver.GetCommandText(entry, readCommand).Trim();
            string readLabel = ScopeModelFields.Of(readCommand).Label;

            if (readText.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"Fill in \"{readLabel}\" first - CRT sets the value the scope already has, so trying this changes nothing.");
            }

            string reply = await ScopeCommandTrial.QueryAsync(client, readText, readCommand, log, cancellationToken).ConfigureAwait(false);

            if (reply.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"\"{readLabel}\" answered with an empty line - make that one work first.");
            }

            string set = ScopeFormatting.FillText(text, reply);

            await ScopeCommandTrial.SendAsync(client, set, log, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(client, entry, $"Sent {set} - the value the scope had.", log, cancellationToken).ConfigureAwait(false);
        }

        // ###########################################################################################
        // A command setting the waveform reader tried, and the reader put back: its setting read first, the command sent and the setting read
        // again - said - then set back as it was found. Nothing is sent without the reading and the command setting it back.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryFixedAsync(
            IScopeClient client,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            ScopeCommand setBackCommand,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            string readText = ScopeCommandResolver.GetCommandText(entry, readCommand).Trim();
            string setBackText = ScopeCommandResolver.GetCommandText(entry, setBackCommand).Trim();

            foreach ((ScopeCommand needed, string neededText) in new[] { (readCommand, readText), (setBackCommand, setBackText) })
            {
                if (neededText.Length == 0)
                {
                    return new ScopeTrialOutcome(
                        false, $"Fill in \"{ScopeModelFields.Of(needed).Label}\" first - CRT puts the setting back as it finds it, so trying this changes nothing.");
                }
            }

            string found = await ScopeCommandTrial.QueryAsync(client, readText, readCommand, log, cancellationToken).ConfigureAwait(false);

            if (found.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"\"{ScopeModelFields.Of(readCommand).Label}\" answered with an empty line - make that one work first.");
            }

            await ScopeCommandTrial.SendAsync(client, text, log, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome tried = await ScopeCommandTrial.AfterSendingAsync(client, entry, $"Sent {text}.", log, cancellationToken).ConfigureAwait(false);
            string now = await ScopeCommandTrial.QueryAsync(client, readText, readCommand, log, cancellationToken).ConfigureAwait(false);

            string back = ScopeFormatting.FillText(setBackText, found);
            await ScopeCommandTrial.SendAsync(client, back, log, cancellationToken).ConfigureAwait(false);
            ScopeTrialOutcome restored = await ScopeCommandTrial.AfterSendingAsync(
                client, entry, $"Put back as found: {found}.", log, cancellationToken).ConfigureAwait(false);

            return new ScopeTrialOutcome(tried.Worked && restored.Worked, $"{tried.Reply} It then read \"{now}\". {restored.Reply}");
        }

        // ###########################################################################################
        // A trigger's "on channel 1" tried only where it looks at channel 1 already - there is no command setting it back to another, so
        // trying it elsewhere would change the scope.
        // ###########################################################################################
        private static async Task<ScopeTrialOutcome> TryTriggerChannelAsync(
            IScopeClient client,
            OscilloscopeEntry entry,
            string text,
            ScopeCommand readCommand,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            string readText = ScopeCommandResolver.GetCommandText(entry, readCommand).Trim();
            string readLabel = ScopeModelFields.Of(readCommand).Label;

            if (readText.Length == 0)
            {
                return new ScopeTrialOutcome(false, $"Fill in \"{readLabel}\" first - CRT tries this only where the trigger is on channel 1 already.");
            }

            string found = await ScopeCommandTrial.QueryAsync(client, readText, readCommand, log, cancellationToken).ConfigureAwait(false);

            if (!ScopeCommandTrial.IsChannel1(found))
            {
                return new ScopeTrialOutcome(
                    false,
                    $"The trigger looks at \"{found}\" - CRT would move it to channel 1 and could not put it back. Set it to channel 1 on the scope, and try again.");
            }

            await ScopeCommandTrial.SendAsync(client, text, log, cancellationToken).ConfigureAwait(false);

            return await ScopeCommandTrial.AfterSendingAsync(client, entry, $"Sent {text} - it was on channel 1 already.", log, cancellationToken).ConfigureAwait(false);
        }

        // Channel 1 as Rigol's answers say it: "CHAN1", "CHANNEL1".
        internal static bool IsChannel1(string answer)
        {
            string trimmed = answer.Trim();
            return trimmed.StartsWith("CHAN", StringComparison.OrdinalIgnoreCase) && trimmed.EndsWith('1');
        }

        // Each command of a value on its own (ScopeFormatting.SplitCommands), as it is sent.
        private static async Task SendAsync(IScopeClient client, string text, Action<string> log, CancellationToken cancellationToken)
        {
            foreach (string command in ScopeFormatting.SplitCommands(text))
            {
                log($"SCPI >> {command}");
                await client.SendAsync(command, cancellationToken).ConfigureAwait(false);
            }
        }

        // The model's "Finished" and "Last error" after a command that answers nothing - each only
        // when the model has it.
        private static async Task<ScopeTrialOutcome> AfterSendingAsync(
            IScopeClient client,
            OscilloscopeEntry entry,
            string sent,
            Action<string> log,
            CancellationToken cancellationToken)
        {
            string finishedText = entry.OperationComplete.Trim();
            string errorText = entry.DrainErrorQueue.Trim();
            string said = sent;

            if (finishedText.Length > 0)
            {
                string finished = await ScopeCommandTrial.QueryAsync(client, finishedText, ScopeCommand.OperationComplete, log, cancellationToken).ConfigureAwait(false);
                said += $" Finished: {finished}.";
            }

            if (errorText.Length == 0)
            {
                return new ScopeTrialOutcome(true, said);
            }

            string error = await ScopeCommandTrial.QueryAsync(client, errorText, ScopeCommand.DrainErrorQueue, log, cancellationToken).ConfigureAwait(false);

            return ScopeCommandTrial.IsAnError(error)
                ? new ScopeTrialOutcome(false, $"{said} But the scope says: {error}")
                : new ScopeTrialOutcome(true, $"{said} Last error: {error}");
        }

        private static async Task<string> QueryAsync(IScopeClient client, string text, ScopeCommand command, Action<string> log, CancellationToken cancellationToken)
        {
            log($"SCPI >> {text}");

            string reply = (await client.QueryLineAsync(text, cancellationToken).ConfigureAwait(false) ?? string.Empty).Trim();

            log($"SCPI << {(command == ScopeCommand.Identify ? ScopeFormatting.MaskIdentifyResponseSerial(reply) : reply)}");

            return reply;
        }

        private static ScopeTrialOutcome ReadNumber(string reply, Func<double, string> format) =>
            double.TryParse(reply, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                ? new ScopeTrialOutcome(true, $"{reply} - read as {format(value)}")
                : new ScopeTrialOutcome(false, $"The scope answered \"{reply}\", which is no number CRT can read.");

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
