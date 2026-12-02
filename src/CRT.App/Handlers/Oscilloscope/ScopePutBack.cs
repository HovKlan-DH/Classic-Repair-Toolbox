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
    //   - each command is followed by "*OPC?" - once the scope answers, it has taken or refused what came before;
    //   - a setting "<header> <value>" is read back as "<header>?" and sent once more when it did not hold
    //     (ScopeSnapshot.SameAnswer: "1.400000e+06" is 1400000) - a range's two halves together (RangeAsync);
    //   - running again is waited for: asked at once after ":RUN" the DS2202A says "STOP", and runs some 0.3 s later.
    // What still did not go back the caller's snapshot says (ScopeSnapshot.ChangesTo).
    // Rigol's commands - the readers using it are Rigol's (WaveformFamilies.RigolDs). Channel 1 only.
    // ###########################################################################################
    public static class ScopePutBack
    {
        // The scope has taken every command before it once it answers this.
        public const string Finished = "*OPC?";

        public const string Run = ":RUN";

        public const string Status = ":TRIGger:STATus?";

        // A whole put-back: every step, its checks and the wait for running again.
        public static readonly TimeSpan Within = TimeSpan.FromSeconds(10);

        // How long running again is waited for - ":RUN" sent once more halfway.
        public static readonly TimeSpan RunningAgainWithin = TimeSpan.FromSeconds(2);

        public static readonly TimeSpan LookEvery = TimeSpan.FromMilliseconds(50);

        // ###########################################################################################
        // Each command sent and waited for, a setting read back and sent once more when it did not hold. One that fails
        // leaves the others to try; only the token ends it.
        // ###########################################################################################
        public static async Task SendAsync(IScopeClient scope, IEnumerable<string> commands, CancellationToken cancellationToken)
        {
            foreach (string command in commands.Where(command => command.Length > 0))
            {
                try
                {
                    await SendAndWaitAsync(scope, command, cancellationToken);
                    if (!await HoldsAsync(scope, command, cancellationToken))
                    {
                        await SendAndWaitAsync(scope, command, cancellationToken);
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
        public static async Task RangeAsync(IScopeClient scope, string startCommand, string stopCommand, CancellationToken cancellationToken)
        {
            try
            {
                await SendAndWaitAsync(scope, startCommand, cancellationToken);
                await SendAndWaitAsync(scope, stopCommand, cancellationToken);
                if (await HoldsAsync(scope, startCommand, cancellationToken) && await HoldsAsync(scope, stopCommand, cancellationToken))
                {
                    return;
                }

                await SendAndWaitAsync(scope, stopCommand, cancellationToken);
                await SendAndWaitAsync(scope, startCommand, cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                // The snapshot after says what did not go back.
            }
        }

        // Whether the setting a command sets reads back as it sets it - a command without a value always does.
        public static async Task<bool> HoldsAsync(IScopeClient scope, string command, CancellationToken cancellationToken) =>
            SettingOf(command) is not { } setting
            || ScopeSnapshot.SameAnswer((await scope.QueryLineAsync(setting.Query, cancellationToken)).Trim(), setting.Value);

        // ###########################################################################################
        // Until it says it runs - anything but "STOP" (armed, triggered, "AUTO") - at most RunningAgainWithin.
        // ###########################################################################################
        public static async Task RunningAgainAsync(
            IScopeClient scope, Func<TimeSpan, CancellationToken, Task> pause, CancellationToken cancellationToken)
        {
            bool sentAgain = false;
            for (TimeSpan waited = TimeSpan.Zero; waited <= RunningAgainWithin; waited += LookEvery)
            {
                string status = (await scope.QueryLineAsync(Status, cancellationToken)).Trim();
                if (!string.Equals(status, "STOP", StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                if (!sentAgain && waited >= RunningAgainWithin / 2)
                {
                    await SendAndWaitAsync(scope, Run, cancellationToken);
                    sentAgain = true;
                }

                await pause(LookEvery, cancellationToken);
            }
        }

        // ###########################################################################################
        // The same, each within its own Within and saying nothing - the snapshot after says what did not go back. For a
        // put-back in a "finally": the caller's own token may be what ended the work.
        // ###########################################################################################
        public static async Task QuietlyAsync(IScopeClient scope, IEnumerable<string> commands)
        {
            using var within = new CancellationTokenSource(Within);
            try
            {
                await SendAsync(scope, commands, within.Token);
            }
            catch (Exception)
            {
                // Out of time, or the scope gone.
            }
        }

        public static async Task RunningAgainQuietlyAsync(IScopeClient scope, Func<TimeSpan, CancellationToken, Task> pause)
        {
            using var within = new CancellationTokenSource(Within);
            try
            {
                await RunningAgainAsync(scope, pause, within.Token);
            }
            catch (Exception)
            {
                // Out of time, or the scope gone.
            }
        }

        // "<header> <value>" read back as "<header>?" - none for a command without a value (":RUN").
        internal static (string Query, string Value)? SettingOf(string command)
        {
            int space = command.IndexOf(' ', StringComparison.Ordinal);
            return space > 0 && space < command.Length - 1
                ? (command[..space] + "?", command[(space + 1)..].Trim())
                : null;
        }

        private static async Task SendAndWaitAsync(IScopeClient scope, string command, CancellationToken cancellationToken)
        {
            await scope.SendAsync(command, cancellationToken);
            await scope.QueryLineAsync(Finished, cancellationToken);
        }
    }
}
