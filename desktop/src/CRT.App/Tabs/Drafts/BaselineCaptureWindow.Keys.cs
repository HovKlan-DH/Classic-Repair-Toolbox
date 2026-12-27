using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's KEYS (see BaselineCaptureWindow.axaml.cs for the file map). In the virtual oscilloscope the owner's list,
    // along its foot (owner request, 2026-12-06; ComponentPaneWording.RunKeys): Enter captures the pin, Up and Down the trigger level,
    // numpad + and - the time per division, numpad 1 and 2 the volts, Left and Right the pin before and after - and numpad ".", "*" and
    // "/" (clear statistics, single, run) only for an image capture, whose screen they are of. The number keys going to a pin and Space to
    // the first went that day ("remove the option to go directly to a pin number by pressing 0-9. Remove "Space" functionality"). On the
    // selector page Enter is the capture button, Left and Right the pin before and after, Escape stops a round or closes.
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        // A command of the model's being sent - one at a time.
        private bool thisCommandInFlight;

        // ###########################################################################################
        // In a text box only Enter (here it puts the fields into the draft; a box of several lines keeps it for its new line) and Escape are
        // the window's; the rest are the box's.
        //
        // *** NONE WHILE THE WINDOW WAITS (code review, 2026-11-21). *** A capture first waits for the oscilloscope to be set for its
        // pin before any "please wait" is up: Left then set the oscilloscope for another pin, and the capture was stored with that pin's
        // settings. Nor while a pin is looked at before its capture (Scouting.cs; code review, 2026-12-11: a key set the oscilloscope under
        // the look, and the pin was captured at another time per division than the one the look chose). Space on a line's checkbox checks it.
        // ###########################################################################################
        private void OnWindowKeyDown(object? sender, KeyEventArgs e)
        {
            if (this.IsBusy)
            {
                // A deep capture waits for the trigger and reads for seconds: Escape calls it off, "Cancel capture"'s key. A look is the
                // round's, which Escape stops - the look ends with it.
                if (e.Key == Key.Escape && this.thisWorking)
                {
                    this.thisDeepCancel?.Cancel();
                }
                else if (e.Key == Key.Escape && this.thisLooking)
                {
                    this.StopRun(null);
                }

                e.Handled = true;
                return;
            }

            if ((e.KeyModifiers & (KeyModifiers.Control | KeyModifiers.Alt | KeyModifiers.Meta)) != 0)
            {
                return;
            }

            // Space on a line's checkbox checks it.
            if (e.Key == Key.Space && e.Source is ToggleButton)
            {
                return;
            }

            bool inBox = e.Source is TextBox;

            // Here - not in the virtual oscilloscope - nothing sets the oscilloscope (owner request, 2026-12-05): the keys that turn it are
            // that window's own.
            bool onScope = sender is BaselineRunWindow;

            switch (e.Key)
            {
                // A field's own list open: Escape is the list's.
                case Key.Escape when ComponentPane.AutoCompleteBoxOf(e.Source) is { IsDropDownOpen: true }:
                    return;

                // A round is stopped first; pressed again, the window closes.
                case Key.Escape when this.thisRun is not null:
                    this.StopRun(null);
                    break;

                case Key.Escape:
                    this.Close();
                    break;

                // In a field: what it holds into the draft - once a pick from its own list has reached it. A box of several lines keeps
                // Enter for its new line.
                case Key.Enter when !onScope && inBox:
                    if (e.Source is TextBox { AcceptsReturn: false })
                    {
                        Dispatcher.UIThread.Post(this.CommitEdits, DispatcherPriority.Background);
                    }

                    return;

                // On the page, the capture button (owner request, 2026-12-06): it starts going round the pins - and in a round, captures
                // the pin shown, as Enter does in the virtual oscilloscope.
                case Key.Enter when !onScope && this.thisRun is null:
                    this.StartRun();
                    break;

                case Key.Enter:
                    _ = this.CaptureFromKeyAsync();
                    break;

                case Key.Left when !inBox:
                    this.GoBy(-1);
                    break;

                case Key.Right when !inBox:
                    this.GoBy(1);
                    break;

                case Key key when onScope && !inBox && VirtualScopeKeys.ControlOf(key) is VirtualScopeControl control:
                    this.Turn(control);
                    break;

                // The oscilloscope's own acquisition - for an image capture alone, whose screen it is.
                case Key.Decimal when onScope && !inBox && !this.IsDeepWanted:
                    _ = this.RunScopeCommandAsync(ScopeCommandPalette.ClearStatistics);
                    break;

                case Key.Multiply when onScope && !inBox && !this.IsDeepWanted:
                    _ = this.RunScopeCommandAsync(ScopeCommandPalette.Single);
                    break;

                case Key.Divide when onScope && !inBox && !this.IsDeepWanted:
                    _ = this.RunScopeCommandAsync(ScopeCommandPalette.Run);
                    break;

                default:
                    return;
            }

            e.Handled = true;
        }

        private async Task CaptureFromKeyAsync()
        {
            try
            {
                await this.CaptureAsAskedAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"Capturing a pin's oscilloscope baseline failed - [{ex}]");
            }
        }

        private void WithScope(Action<IBaselineScope> act)
        {
            if (this.thisConnected && this.thisHost?.Scope is { } scope)
            {
                act(scope);
            }
        }

        // A command of the model's run - one at a time, as the popup sends them.
        private async Task RunScopeCommandAsync(ScopeCommandPalette command)
        {
            if (this.thisCommandInFlight || !this.thisConnected || this.thisHost?.Scope is not { } scope)
            {
                return;
            }

            this.thisCommandInFlight = true;

            try
            {
                await scope.RunCommandAsync(command, CancellationToken.None);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Sending [{command}] to the oscilloscope failed - [{ex.Message}]");
            }
            finally
            {
                this.thisCommandInFlight = false;
            }
        }
    }
}
