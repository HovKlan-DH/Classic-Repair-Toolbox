using System;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE OSCILLOSCOPE'S OWN FREQUENCY COUNTER - the six digits in its screen's corner (owner report, 2026-12-03: "my last measurement was
    // stable on 985.257 kHz, but it shows as 985.261 kHz"). Measured on the owner's DS2202A that day: its counter said 985,257.3 Hz where the 690
    // periods in its memory, every edge of them to a fifth of a nanosecond, are 985,261.5 Hz - the counter and the sampling run
    // four parts in a million apart, and no working out of the points gets there. So it is asked, and where it agrees with the recording
    // to a fifth of a thousandth its number is the one said (PinReadingWords.FrequencyOf).
    //
    // Asked only where it is told to count channel 1, and never set - by the model's "Read counter channel" and "Read counter frequency"
    // (ScopeCommands), not at all by a model without them. An oscilloscope that does not know the question answers nothing: it is asked
    // once, for a moment, and no more on that session.
    // ###########################################################################################
    public sealed class ScopeCounter
    {
        public static readonly TimeSpan AnswerWithin = TimeSpan.FromSeconds(1.5);

        private const double MostHertz = 1e11;

        private bool thisHasNone;

        // The frequency it counts on channel 1, null where it counts none.
        public async Task<double?> ReadAsync(IScopeClient scope, ScopeCommands commands, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(commands);

            if (this.thisHasNone || !commands.Has(ScopeCommand.QueryCounterSource) || !commands.Has(ScopeCommand.QueryCounterValue))
            {
                return null;
            }

            using var within = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            within.CancelAfter(AnswerWithin);

            try
            {
                string source = (await scope.QueryLineAsync(commands[ScopeCommand.QueryCounterSource], within.Token)).Trim();

                if (!source.StartsWith("CHAN", StringComparison.OrdinalIgnoreCase) || !source.EndsWith('1'))
                {
                    return null;
                }

                string value = (await scope.QueryLineAsync(commands[ScopeCommand.QueryCounterValue], within.Token)).Trim();

                return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double hertz) && hertz is > 0 and < MostHertz ? hertz : null;
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                this.thisHasNone = true;
                return null;
            }
        }
    }
}
