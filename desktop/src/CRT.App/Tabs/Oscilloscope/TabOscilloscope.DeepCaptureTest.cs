using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // TabOscilloscope.DeepCaptureTest.cs - "TEST DEEP CAPTURE" (the deep capture plan, owner request 2026-12-01: "The tests that
    // can be done in "Oscilloscope" tab to test this for my scope and other scopes"): whether CRT can take a deep capture of a
    // pin on the scope connected, with the model's values - run by DeepCaptureTest on the tab's own session (never a second
    // connection), each command in the communication log, each step shown on the "Test results" screen as it ends
    // (TabOscilloscope.TestResults.cs), the boxes of the values it found wrong framed red in "Edit my model".
    //
    // *** IT MUST PASS BEFORE A DEEP CAPTURE IS OFFERED, AND WHAT IT MEASURES IS USED *** (owner request, 2026-12-05: "I do not
    // understand the value for the user to provide this, when it can be measured ... use the speed value from the test, that should
    // be mandatory to pass, before "Deep capture" can be run"; asked, "Read speed + X-axis"): the divisions across the screen and the
    // read speed are no values of a model since - a pass is kept on this computer per model (UserSettings.DeepCaptureTestsPassed,
    // DeepCaptureTestPass) with a checksum of the values tested, and a deep capture is offered on the model only while its values are
    // still those (TabOscilloscope.MeasuredOn). Any value changed - a box, a published model updated - is tested again.
    //
    // AND THE NEXT STEP WHEN THE MODEL'S VALUES ARE MISSING OR WRONG (owner request, 2026-12-01: "When I click "Test deep
    // capture", and its data has not been changed yet in "Edit my model", then there should be a button link for that, as it is
    // not clear"): "Edit my model" for a model of the user's own; for a shipped one, nobody's to change here, "Make my own copy"
    // - "<model> (my version)", which "Send it as" offers as an update of the shipped one - opened in the editor, the boxes framed
    // as the test left them. ("Fill in from my scope", finding the values out from the scope, lasted a day - owner decision,
    // 2026-12-01: proven on one scope, "error prone ... people complain that the 'fill data from scope' does not work".)
    //
    // FOR EVERYBODY since 2026-12-03 (owner request: "please do enable this functionality for all" - the administrator's alone for a
    // day until then): where the model picked has passed it, "Capture from oscilloscope pin-by-pin" and the component info
    // window's collections offer a deep capture (DeepBaselines.cs).
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        internal const string TestDeepCapture = "Test deep capture";

        internal const string DeepTestRunningIntro = "Keep the probe where it is until the test ends.";

        internal const string NoValuesOnShippedModel =
            "This model has no deep capture values yet, and a shipped model is not yours to change here. Press \"Make my own " +
            "copy\" and fill them in under \"Deep capture\" - each box says where its value comes from.";

        internal const string NoValuesOnOwnModel =
            "Your model has no deep capture values yet. Fill them in under \"Deep capture\" in \"Edit my model\" - each box says " +
            "where its value comes from.";

        internal const string DeepCaptureNowOffered =
            "Every step passed, and what it measured is kept for this model on this computer. \"Capture from oscilloscope " +
            "pin-by-pin\" and the component info window now offer a deep capture with it - until a value of the model changes, " +
            "when it is tested again.";

        // The run under way, and an own copy being made - a test waits for them.
        private Task thisDeepTestRun = Task.CompletedTask;
        private Task thisOwnCopyRun = Task.CompletedTask;

        internal Task DeepTestRunForTests => this.thisDeepTestRun;

        internal Task OwnCopyRunForTests => this.thisOwnCopyRun;

        private void InitializeDeepCaptureTest()
        {
            // On while the tab has a session, as "Run full test suite" is.
            this.TestDeepCaptureButton.Bind(IsEnabledProperty, this.RunFullTestSuiteButton.GetObservable(IsEnabledProperty));
            this.thisModelTestDeepCaptureButton.Bind(IsEnabledProperty, this.RunFullTestSuiteButton.GetObservable(IsEnabledProperty));
        }

        private void OnTestDeepCaptureClick(object? sender, RoutedEventArgs e) =>
            this.thisDeepTestRun = this.RunDeepCaptureTestAsync();

        // ###########################################################################################
        // The test on the model selected, over the tab's session - guarded as a whole: a click has no caller to tell.
        // ###########################################################################################
        private async Task RunDeepCaptureTestAsync()
        {
            if (this.GetSelectedOscilloscope() is not { } selected)
            {
                return;
            }

            this.BeginTestResults(
                TabOscilloscope.TestDeepCapture, selected, $"Testing a deep capture on {TabOscilloscope.ModelName(selected)}", TabOscilloscope.DeepTestRunningIntro);
            DeepTestResult? ended = null;

            try
            {
                // ### Called off as CRT goes (code review, 2026-12-07; PutBackDeepRunAsync): its capture sets the memory depth and stops the
                // oscilloscope, and stops at its next exchange, putting it back, while CRT waits for it (HoldsDeepRun).
                //
                // ### WITH A LIMIT OF ITS OWN (code review, 2026-12-07): the session's for any work AND the longest its capture waits for the
                // memory to fill. Under the session's 30 seconds alone it could never pass on a slow time base - some 28 s of filling alone
                // at 2 s/div on a 14-division screen - and the session ended "timed out".
                this.AppendOutputLine("---", TabOscilloscope.TestDeepCapture);
                await this.RunWithEstablishedOscilloscopeSessionAsync(
                    async (scopeClient, model, cancellationToken) =>
                    {
                        var test = new DeepCaptureTest(new LoggedScopeClient(scopeClient, this.AppendOutputLine), model);
                        ended = await test.RunAsync(this.AddTestStep, cancellationToken);
                    },
                    this.thisLeaving.Token,
                    limit: this.SessionLimit + TimeSpan.FromSeconds(DeepMemoryReader.MostFillSeconds));
            }
            catch (Exception ex)
            {
                Logger.Critical($"Test deep capture failed - [{ex}]");
                this.AppendOutputLine("Critical", $"Oscilloscope action failed: {ex.Message}");
            }

            // After the steps the pool posted, so it lands under them.
            await Dispatcher.UIThread.InvokeAsync(() =>
            {
                if (ended is { } result)
                {
                    this.ShowDeepTestResult(selected, result);
                }
                else
                {
                    this.EndTestResults(
                        passed: false,
                        $"The deep capture test on {TabOscilloscope.ModelName(selected)} did not end",
                        "The communication log says why.");
                }
            });
        }

        // ###########################################################################################
        // The test's end: whether it passed - then what it measured kept for the model as it is now, which is what offers a deep
        // capture - the boxes of the values it found wrong framed red, and the results to copy.
        // ###########################################################################################
        private void ShowDeepTestResult(OscilloscopeEntry model, DeepTestResult result)
        {
            foreach (string key in result.ProblemKeys)
            {
                this.NoteTestMark(key, worked: false);
            }

            if (result.Measured is { } measured && model.Row is { } row)
            {
                UserSettings.SetDeepCaptureTestPassed(model.Brand, model.SeriesOrModel, DeepCaptureTestPass.Of(row, measured, DateTime.UtcNow));
            }

            bool valuesMissing = result.Steps.Count > 0 && result.Steps[0].Outcome == TestOutcome.Failed;
            this.EndTestResults(
                result.Passed,
                result.Passed
                    ? $"{TabOscilloscope.ModelName(model)} can take a deep capture"
                    : $"{TabOscilloscope.ModelName(model)} did not pass every step",
                result.Passed ? TabOscilloscope.DeepCaptureNowOffered
                    : valuesMissing ? (model.IsOwn ? TabOscilloscope.NoValuesOnOwnModel : TabOscilloscope.NoValuesOnShippedModel)
                    : model.IsOwn ? TabOscilloscope.FailedOnOwnModel : TabOscilloscope.FailedOnShippedModel);
        }

        // ###########################################################################################
        // A shipped model's own copy, "<model> (my version)" - the one there already when the user has it - selected on the
        // same session (the editor's refresh keeps it) and opened in "Edit my model", its "Deep capture" values to be typed.
        // ###########################################################################################
        private async Task MakeOwnCopyAsync()
        {
            if (this.thisTestShown?.Model is not { IsOwn: false, Row: { } published })
            {
                return;
            }

            if (DataManager.OwnScopeModelsProblem is string notReadable)
            {
                this.TestResultsIntroText.Text = notReadable;
                return;
            }

            string vendor = published.Brand.Trim();
            string name = published.SeriesOrModel.Trim() + OwnOscilloscopeModels.MyVersionSuffix;
            if (TabOscilloscope.OwnModelNamed(vendor, name) is null)
            {
                if (OscilloscopeModelRules.NameProblem(vendor, name, TabOscilloscope.EveryModel()) is string problem)
                {
                    this.TestResultsIntroText.Text = problem;
                    return;
                }

                Task<string?> save = DataManager.SaveOwnScopeModelsAsync(
                    DataManager.OwnScopeModels.Append(OscilloscopeModelRules.CopyOf(published, vendor, name)).ToList());
                this.thisLastModelSave = save;
                this.RefreshModelLists(vendor, name);
                if (await save is string failure)
                {
                    this.TestResultsIntroText.Text = failure;
                    return;
                }
            }
            else
            {
                this.RefreshModelLists(vendor, name);
            }

            this.TestResultsActionsPanel.IsVisible = false;
            this.MoveTestMarks(published.Brand, published.SeriesOrModel, vendor, name);
            this.ShowModelToEdit(vendor, name);
            this.BringFirstFailedBoxIntoView();
        }

        // ###########################################################################################
        // The scope's connection with every command and answer in the communication log, as the tab's own commands are.
        // ###########################################################################################
        private sealed class LoggedScopeClient(IScopeClient scope, Action<string, string> log) : IScopeClient
        {
            public async Task SendAsync(string commandText, CancellationToken cancellationToken)
            {
                log("Debug", $"SCPI >> {commandText}");
                await scope.SendAsync(commandText, cancellationToken);
            }

            public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
            {
                log("Debug", $"SCPI >> {commandText}");
                string answer = await scope.QueryLineAsync(commandText, cancellationToken);
                log("Debug", $"SCPI << {answer.Trim()}");
                return answer;
            }

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
                this.BlockAsync(commandText, () => scope.QueryBinaryBlockAsync(commandText, cancellationToken));

            public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
                this.BlockAsync(commandText, () => scope.QueryBinaryBlockAsync(commandText, bytesOf, cancellationToken));

            private async Task<byte[]> BlockAsync(string commandText, Func<Task<byte[]>> ask)
            {
                log("Debug", $"SCPI >> {commandText}");
                byte[] answer = await ask();
                log("Debug", $"SCPI << {answer.Length:N0} bytes");
                return answer;
            }
        }
    }
}
