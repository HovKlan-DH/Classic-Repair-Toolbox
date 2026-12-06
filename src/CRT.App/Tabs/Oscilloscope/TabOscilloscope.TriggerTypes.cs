using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "RUN FULL TEST SUITE" ON WHAT THE MODEL TRIGGERS ON (owner request, 2026-12-04: "For the new SCPI commands then please populate them in
    // the "Edit my model""; ScopeTriggerTypes). Its readings run as every palette does, their answers kept here; then every trigger type the
    // model has is set - a pulse at the width the scope has for it - and the trigger PUT BACK AS IT WAS FOUND, whatever came of them. Nothing is
    // set where CRT could not put it back - another kind of trigger, an answer it cannot read, no command for the type found: the types are
    // passed over then, and why said.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        // The suite's answers of what the scope triggers on, by the command that read them - the suite runs one step at a time.
        private readonly Dictionary<ScopeCommand, string> thisTriggerAnswers = new();

        private void ForgetTriggerAnswers() => this.thisTriggerAnswers.Clear();

        private void NoteTriggerAnswer(ScopeCommand command, string response) => this.thisTriggerAnswers[command] = response.Trim();

        // A number the suite read - a pulse's width, the pulse trigger's level - null when not read or no number.
        private double? TriggerValueRead(ScopeCommand read) =>
            this.thisTriggerAnswers.TryGetValue(read, out string? answer)
            && double.TryParse(answer, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && double.IsFinite(value)
                ? value
                : null;

        private string? TriggerAnswer(ScopeCommand read) => this.thisTriggerAnswers.TryGetValue(read, out string? answer) ? answer : null;

        // Why "Run full test suite" passes `palette` over (ScopeCommandPaletteDefinitions.IsPassedOver).
        private static string PassedOverWhy(ScopeCommandPalette palette, OscilloscopeEntry model)
        {
            ScopeCommand command = ScopeCommandPaletteDefinitions.GetCommands(palette)[0];

            return !string.IsNullOrWhiteSpace(ScopeCommandResolver.GetCommandText(model, command)) && ScopeTriggerTypes.ReadFor(command) is ScopeCommand read
                ? $"this model has no \"{ScopeModelFields.Of(read).Label}\" to take its value from"
                : "this model has no command for it";
        }

        // ###########################################################################################
        // Every trigger type the model has, set, and the trigger put back as it was found.
        // ###########################################################################################
        private async Task ExecuteTriggerTypesAsync(IScopeClient scopeClient, OscilloscopeEntry model, CancellationToken cancellationToken, SuiteSteps? steps = null)
        {
            List<ScopeCommandPalette> types = ScopeTriggerTypes.Setting.Select(ScopeCommandPaletteDefinitions.PaletteOf).ToList();
            List<ScopeCommandPalette> tried = types.Where(palette => !ScopeCommandPaletteDefinitions.IsPassedOver(palette, model)).ToList();

            foreach (ScopeCommandPalette palette in types.Except(tried))
            {
                string passedOver = TabOscilloscope.PassedOverWhy(palette, model);
                this.AppendOutputLine("Debug", "---");
                this.AppendOutputLine("Info", $"{ScopeModelFields.Of(ScopeCommandPaletteDefinitions.GetCommands(palette)[0]).Label}: {passedOver} - passed over");
                steps?.Skip(palette, TabOscilloscope.PassedOverStep(passedOver));
            }

            if (tried.Count == 0)
            {
                return;
            }

            ScopeTrigger? found = ScopeTriggerTypes.Read(
                this.TriggerAnswer(ScopeCommand.QueryTriggerMode),
                this.TriggerAnswer(ScopeCommand.QueryTriggerEdge),
                this.TriggerAnswer(ScopeCommand.QueryPulseTrigger),
                this.TriggerAnswer(ScopeCommand.QueryPulseWidthLonger),
                this.TriggerAnswer(ScopeCommand.QueryPulseWidthShorter));

            string? why = found is null
                ? "the scope triggers on something CRT cannot set again, and CRT puts the trigger back as it finds it - set it to trigger on a rising edge to try them"
                : string.IsNullOrWhiteSpace(ScopeCommandResolver.GetCommandText(model, ScopeTriggerTypes.CommandOf(found)))
                    ? $"the scope triggers on {found.Words}, and this model has no \"{ScopeModelFields.Of(ScopeTriggerTypes.CommandOf(found)).Label}\" to put it back with"
                    : null;

            if (why is not null || found is null)
            {
                this.AppendOutputLine("Debug", "---");
                this.AppendOutputLine("Info", $"{string.Join(", ", tried.Select(palette => ScopeModelFields.Of(ScopeCommandPaletteDefinitions.GetCommands(palette)[0]).Label))}: {why} - passed over");
                foreach (ScopeCommandPalette palette in tried)
                {
                    steps?.Skip(palette, TabOscilloscope.PassedOverStep(why ?? string.Empty));
                }

                return;
            }

            try
            {
                foreach (ScopeCommandPalette palette in tried)
                {
                    if (steps is null)
                    {
                        await this.ExecutePaletteAsync(scopeClient, model, palette, cancellationToken).ConfigureAwait(false);
                    }
                    else
                    {
                        await steps.RunAsync(palette, () => this.ExecutePaletteAsync(scopeClient, model, palette, cancellationToken)).ConfigureAwait(false);
                    }
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                await this.PutTriggerBackAsync(scopeClient, model, found, cancellationToken, quietly: true).ConfigureAwait(false);
                throw;
            }

            await this.PutTriggerBackAsync(scopeClient, model, found, cancellationToken, quietly: false).ConfigureAwait(false);
        }

        // The trigger as it was found - its type, a pulse at its own width - with the model's "Finished" and "Last error" after it. Quietly: a
        // failure only logged, the suite's own failure being the one said.
        private async Task PutTriggerBackAsync(IScopeClient scopeClient, OscilloscopeEntry model, ScopeTrigger found, CancellationToken cancellationToken, bool quietly)
        {
            string back = ScopeCommandResolver.GetCommandText(model, ScopeTriggerTypes.CommandOf(found));
            if (found.Pulse is { } pulse)
            {
                back = ScopeFormatting.FillValue(back, pulse.Seconds);
            }

            this.AppendOutputLine("Debug", "---");
            this.AppendOutputLine("Debug", $"Put the trigger back as found, {found.Words}:");

            try
            {
                foreach (string part in ScopeFormatting.SplitCommands(back))
                {
                    this.AppendOutputLine("Debug", $"SCPI >> {part}");
                    await scopeClient.SendAsync(part, cancellationToken).ConfigureAwait(false);
                }

                foreach (ScopeCommand settle in new[] { ScopeCommand.OperationComplete, ScopeCommand.DrainErrorQueue })
                {
                    string text = ScopeCommandResolver.GetCommandText(model, settle);
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        this.AppendOutputLine("Debug", $"SCPI >> {text}");
                        this.AppendOutputLine("Debug", $"SCPI << {await scopeClient.QueryLineAsync(text, cancellationToken).ConfigureAwait(false)}");
                    }
                }

                this.AppendOutputLine("Info", $"Trigger put back as found: {found.Words}");
            }
            catch (Exception ex) when (quietly && ex is not OperationCanceledException)
            {
                this.AppendOutputLine("Critical", $"The trigger could not be put back as found ({found.Words}): {ex.Message}");
            }
        }
    }
}
