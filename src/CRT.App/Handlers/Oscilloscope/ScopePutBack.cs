using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // AN OSCILLOSCOPE PUT BACK AS IT WAS FOUND - ONE SETTING AT A TIME, EACH CHECKED (the deep capture plan, 2026-12-01).
    //
    // Measured on the DS2202A that day, two runs of two of a deep capture's put-back: after a deep read it went out as
    // one burst - the waveform reader's channel, mode, read range and format, the sweep, ":RUN" and the depth, each its own
    // write within the same millisecond - and the scope took the mode and the depth but kept the deep read's read range,
    // 20,001 to 120,000; the second time it stayed stopped too. Sent one at a time it still kept that range one run of five
    // - start and stop each refused twice, no error said - so silence is no proof anything was taken. So:
    //   - each command is followed by the model's "Finished" ("*OPC?") - once the scope answers, it has taken or refused what came
    //     before;
    //   - a setting is read back by the model's own reading of it (ScopeSetting) and sent once more when it did not hold
    //     (ScopeSnapshot.SameAnswer: "1.400000e+06" is 1400000) - a range's two halves together (RangeAsync);
    //   - running again is waited for: asked at once after ":RUN" the DS2202A says "STOP", and runs some 0.3 s later.
    // What still did not go back the caller's snapshot says (ScopeSnapshot.ChangesTo). Every command is the model's (ScopeCommands).
    // ###########################################################################################
    public static class ScopePutBack
    {
        // A whole put-back: every step, its checks and the wait for running again.
        public static readonly TimeSpan Within = TimeSpan.FromSeconds(10);

        // How long running again is waited for - what makes it run sent once more halfway (ScopeCommands.RunAgain).
        public static readonly TimeSpan RunningAgainWithin = TimeSpan.FromSeconds(2);

        public static readonly TimeSpan LookEvery = TimeSpan.FromMilliseconds(50);

        // ###########################################################################################
        // Each setting sent and waited for, read back and sent once more when it did not hold - and what it has for a scope that does
        // not take it, when it did not hold then either (ScopeSetting.Otherwise). One that fails leaves the others to try; only the
        // token ends it. An empty command is nothing to send.
        // ###########################################################################################
        public static async Task SendAsync(
            IScopeClient scope, ScopeCommands commands, IEnumerable<ScopeSetting> settings, CancellationToken cancellationToken)
        {
            foreach (ScopeSetting setting in settings.Where(setting => setting.Command.Trim().Length > 0))
            {
                try
                {
                    await SendAndWaitAsync(scope, commands, setting.Command, cancellationToken);
                    if (!await HoldsAsync(scope, commands, setting, cancellationToken))
                    {
                        await SendAndWaitAsync(scope, commands, setting.Command, cancellationToken);

                        if (setting.Otherwise.Length > 0 && !await HoldsAsync(scope, commands, setting, cancellationToken))
                        {
                            await SendAndWaitAsync(scope, commands, setting.Otherwise, cancellationToken);
                        }
                    }
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    // The snapshot after says what did not go back.
                }
            }
        }

        // ###########################################################################################
        // A range's start and stop - the waveform reader's - each waited for and both read back; when either did not hold,
        // sent once more in the other order: a start past the stop there is, or a stop before the start, is no range.
        // ###########################################################################################
        public static async Task RangeAsync(
            IScopeClient scope, ScopeCommands commands, ScopeSetting start, ScopeSetting stop, CancellationToken cancellationToken)
        {
            try
            {
                await SendAndWaitAsync(scope, commands, start.Command, cancellationToken);
                await SendAndWaitAsync(scope, commands, stop.Command, cancellationToken);
                if (await HoldsAsync(scope, commands, start, cancellationToken) && await HoldsAsync(scope, commands, stop, cancellationToken))
                {
                    return;
                }

                await SendAndWaitAsync(scope, commands, stop.Command, cancellationToken);
                await SendAndWaitAsync(scope, commands, start.Command, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                // The snapshot after says what did not go back.
            }
        }

        // ###########################################################################################
        // Whether a setting reads back as it was set - one with nothing to read it by always does. Its answer is read as the model's
        // family reads that reading (ScopeSetting.Asked; WaveformFamily.Read), as the value it is held to was.
        // ###########################################################################################
        public static async Task<bool> HoldsAsync(IScopeClient scope, ScopeCommands commands, ScopeSetting setting, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(commands);

            if (string.IsNullOrWhiteSpace(setting.Query) || setting.Value is null)
            {
                return true;
            }

            // Asked as every reading of the model is (ScopeCommands.AskAsync) - a family's own way of asking it included.
            string answer = setting.Asked is ScopeCommand asked
                ? await commands.AskAsync(scope, asked, cancellationToken)
                : (await scope.QueryLineAsync(setting.Query.Trim(), cancellationToken) ?? string.Empty).Trim();

            return ScopeSnapshot.SameAnswer(answer, setting.Value);
        }

        // ###########################################################################################
        // Until it says it runs - anything but "STOP" (armed, triggered, "AUTO") - at most RunningAgainWithin. `runAgain` sent once more
        // halfway: ScopeCommands.RunAgain, so a scope that runs by its sweep goes on in the one it was found with.
        // ###########################################################################################
        public static async Task RunningAgainAsync(
            IScopeClient scope, ScopeCommands commands, string runAgain, Func<TimeSpan, CancellationToken, Task> pause, CancellationToken cancellationToken)
        {
            if (!commands.Has(ScopeCommand.QueryActiveTrigger))
            {
                return;
            }

            bool sentAgain = false;
            for (TimeSpan waited = TimeSpan.Zero; waited <= RunningAgainWithin; waited += LookEvery)
            {
                string answer = await commands.AskAsync(scope, ScopeCommand.QueryActiveTrigger, cancellationToken);
                if (!string.Equals(answer, ScopeAnswers.Stopped, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                if (!sentAgain && waited >= RunningAgainWithin / 2)
                {
                    await SendAndWaitAsync(scope, commands, runAgain, cancellationToken);
                    sentAgain = true;
                }

                await pause(LookEvery, cancellationToken);
            }
        }

        // ###########################################################################################
        // The same, each within its own Within and saying nothing - the snapshot after says what did not go back. For a
        // put-back in a "finally": the caller's own token may be what ended the work.
        // ###########################################################################################
        public static async Task QuietlyAsync(IScopeClient scope, ScopeCommands commands, IEnumerable<ScopeSetting> settings)
        {
            using var within = new CancellationTokenSource(Within);
            try
            {
                await SendAsync(scope, commands, settings, within.Token);
            }
            catch (Exception)
            {
                // Out of time, or the scope gone.
            }
        }

        public static async Task RunningAgainQuietlyAsync(
            IScopeClient scope, ScopeCommands commands, string runAgain, Func<TimeSpan, CancellationToken, Task> pause)
        {
            using var within = new CancellationTokenSource(Within);
            try
            {
                await RunningAgainAsync(scope, commands, runAgain, pause, within.Token);
            }
            catch (Exception)
            {
                // Out of time, or the scope gone.
            }
        }

        // ###########################################################################################
        // `command` sent - each of its commands on its own (ScopeFormatting.SplitCommands) - and the model's "Finished" asked after it,
        // where it has one. Nothing for an empty command.
        // ###########################################################################################
        public static async Task SendAndWaitAsync(IScopeClient scope, ScopeCommands commands, string command, CancellationToken cancellationToken)
        {
            IReadOnlyList<string> parts = ScopeFormatting.SplitCommands(command);
            if (parts.Count == 0)
            {
                return;
            }

            foreach (string part in parts)
            {
                await scope.SendAsync(part, cancellationToken);
            }

            if (commands.Has(ScopeCommand.OperationComplete))
            {
                await scope.QueryLineAsync(commands[ScopeCommand.OperationComplete], cancellationToken);
            }
        }
    }
}
