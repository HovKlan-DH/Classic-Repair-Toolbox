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
    // The screens under the "Oscilloscope" tab's settings.
    public enum OscilloscopeScreen
    {
        CommunicationLog,
        Collections,
        DeepCaptureTest,
    }

    // One step of "Test deep capture" as the "Deep capture test" screen shows it: a mark - Font Awesome's check, cross or
    // dash - its name and what it found.
    public sealed class DeepTestStepRow
    {
        public DeepTestStepRow(DeepTestStep step)
        {
            this.Name = step.Name;
            this.Detail = step.Detail;
            this.IsPassed = step.Outcome == DeepTestOutcome.Passed;
            this.IsFailed = step.Outcome == DeepTestOutcome.Failed;
            this.Mark = step.Outcome switch
            {
                DeepTestOutcome.Passed => "",
                DeepTestOutcome.Failed => "",
                _ => "",
            };
        }

        public string Name { get; }

        public string Detail { get; }

        public bool HasDetail => this.Detail.Length > 0;

        public bool IsPassed { get; }

        public bool IsFailed { get; }

        public string Mark { get; }
    }

    // ###########################################################################################
    // TabOscilloscope.DeepCaptureTest.cs - "TEST DEEP CAPTURE" (the deep capture plan, owner request 2026-12-01: "The tests that
    // can be done in "Oscilloscope" tab to test this for my scope and other scopes"): whether CRT can take a deep capture of a
    // pin on the scope connected, with the model's values - run by DeepCaptureTest on the tab's own session (never a second
    // connection), each command in the communication log, each step shown on the "Deep capture test" screen as it ends. Then
    // "Copy results" for the "Feedback" tab, and, for a model of the user's own, the read speed measured kept in it.
    //
    // AND THE NEXT STEP WHEN THE MODEL'S VALUES ARE MISSING OR WRONG (owner request, the same day: "When I click "Test deep
    // capture", and its data has not been changed yet in "Edit my model", then there should be a button link for that, as it is
    // not clear"): "Edit my model" for a model of the user's own; for a shipped one, nobody's to change here, "Make my own copy"
    // - "<model> (my version)", which "Send it as" offers as an update of the shipped one - opened in the editor. The values
    // are typed, each box saying where its value comes from. ("Fill in from my scope", finding them out from the scope, lasted a
    // day - owner decision, 2026-12-01: proven on one scope, "error prone ... people complain that the 'fill data from scope'
    // does not work".)
    //
    // *** DEEP CAPTURE IS THE ADMINISTRATOR'S ALONE, FOR NOW *** (owner requests, 2026-12-02: "let us for now stick with my scope
    // ... being the only one which can do this deep capture", "only support it for my login, including not showing the "Deep
    // capture test" tab"): "Test deep capture", its screen's tab, the editor's "Deep capture" section and a deep capture in
    // "Capture from oscilloscope pin-by-pin" (DeepBaselines.cs) are there only while the server says the account signed in on
    // the "Maintainer" tab is an administrator (UseAdministrator, handed over by Main) - each with the padlock. A model's
    // values stay where they are, shown or not.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        internal const string DeepTestIntro =
            "Connect to your scope, put the probe on a pin that changes - or on nothing - and press \"Test deep capture\". " +
            "It reads the screen and the scope's memory with the model's \"Deep capture\" values, and puts every setting it " +
            "touches back as it was.";

        private readonly ObservableCollection<DeepTestStepRow> thisDeepTestRows = new();

        // The last test's results, for "Copy results" - and the model it was run on.
        private DeepTestResult? thisDeepTestResult;
        private OscilloscopeEntry? thisDeepTestModel;
        private DateTime thisDeepTestWhen;

        internal const string NoValuesOnShippedModel =
            "This model has no deep capture values yet, and a shipped model is not yours to change here. Press \"Make my own " +
            "copy\" and fill them in under \"Deep capture\" - each box says where its value comes from.";

        internal const string NoValuesOnOwnModel =
            "Your model has no deep capture values yet. Fill them in under \"Deep capture\" in \"Edit my model\" - each box says " +
            "where its value comes from.";

        // The run under way, and an own copy being made - a test waits for them.
        private Task thisDeepTestRun = Task.CompletedTask;
        private Task thisOwnCopyRun = Task.CompletedTask;

        internal Task DeepTestRunForTests => this.thisDeepTestRun;

        internal Task OwnCopyRunForTests => this.thisOwnCopyRun;

        internal ObservableCollection<DeepTestStepRow> DeepTestRowsForTests => this.thisDeepTestRows;

        // The editor's "Deep capture" section: its heading, intro and boxes.
        private readonly List<Control> thisDeepCaptureControls = new();

        internal IReadOnlyList<Control> DeepCaptureControlsForTests => this.thisDeepCaptureControls;

        // ###########################################################################################
        // Whether the account signed in is an administrator, by Main at every change of it (Main.Maintainer.cs).
        // ###########################################################################################
        internal void UseAdministrator(bool isAdministrator)
        {
            this.TestDeepCaptureButton.IsVisible = isAdministrator;
            this.DeepCaptureTestTabButton.IsVisible = isAdministrator;
            this.thisIsAdministrator = isAdministrator;
            foreach (Control control in this.thisDeepCaptureControls)
            {
                control.IsVisible = isAdministrator;
            }

            // Its screen is not left standing under a tab that is gone.
            if (!isAdministrator && this.DeepTestPanel.IsVisible)
            {
                this.ShowOutputTab(OscilloscopeScreen.CommunicationLog);
            }
        }

        // A control of the editor's "Deep capture" section - hidden until UseAdministrator shows it.
        private void AddDeepCaptureControl(Control control)
        {
            control.IsVisible = false;
            this.thisDeepCaptureControls.Add(control);
            this.ModelFieldsPanel.Children.Add(control);
        }

        private static StackPanel BuildDeepCaptureHeading()
        {
            var heading = new StackPanel
            {
                Orientation = Avalonia.Layout.Orientation.Horizontal,
                Spacing = 6,
                Margin = new Thickness(0, 14, 0, 0),
            };
            heading.Children.Add(new TextBlock { Classes = { "ModelHeading" }, Text = "Deep capture" });
            heading.Children.Add(new TextBlock { Classes = { "AdminLock" }, Text = "\uf023" });
            return heading;
        }

        private void InitializeDeepCaptureTest()
        {
            this.DeepTestStepsList.ItemsSource = this.thisDeepTestRows;
            this.DeepTestHeadingText.Text = "Test deep capture";
            this.DeepTestIntroText.Text = TabOscilloscope.DeepTestIntro;

            // On while the tab has a session, as "Run full test suite" is.
            this.TestDeepCaptureButton.Bind(IsEnabledProperty, this.RunFullTestSuiteButton.GetObservable(IsEnabledProperty));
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

            this.ShowOutputTab(OscilloscopeScreen.DeepCaptureTest);
            this.thisDeepTestRows.Clear();
            this.thisDeepTestResult = null;
            this.thisDeepTestModel = selected;
            this.thisDeepTestWhen = DateTime.Now;
            this.DeepTestHeadingText.Text = $"Testing a deep capture on {TabOscilloscope.ModelName(selected)}";
            this.DeepTestIntroText.Text = "Keep the probe where it is until the test ends.";
            this.CopyDeepTestResultsButton.IsVisible = false;
            this.UseMeasuredReadSpeedButton.IsVisible = false;
            this.DeepTestCopiedText.Text = string.Empty;
            this.DeepTestActionsPanel.IsVisible = false;

            try
            {
                this.AppendOutputLine("---", "Test deep capture");
                await this.RunWithEstablishedOscilloscopeSessionAsync(async (scopeClient, model, cancellationToken) =>
                {
                    var test = new DeepCaptureTest(new LoggedScopeClient(scopeClient, this.AppendOutputLine), model);
                    DeepTestResult result = await test.RunAsync(
                        step => Dispatcher.UIThread.Post(() => this.thisDeepTestRows.Add(new DeepTestStepRow(step))),
                        cancellationToken);
                    await Dispatcher.UIThread.InvokeAsync(() => this.ShowDeepTestResult(model, result));
                },
                CancellationToken.None);
            }
            catch (Exception ex)
            {
                Logger.Critical($"Test deep capture failed - [{ex}]");
                this.AppendOutputLine("Critical", $"Oscilloscope action failed: {ex.Message}");
            }

            if (this.thisDeepTestResult == null)
            {
                this.DeepTestHeadingText.Text = $"The deep capture test on {TabOscilloscope.ModelName(selected)} did not end";
                this.DeepTestIntroText.Text = "The communication log says why.";
            }
        }

        // The test's end: whether it passed, the results to copy, and a measured read speed a model of the user's own may keep.
        private void ShowDeepTestResult(OscilloscopeEntry model, DeepTestResult result)
        {
            this.thisDeepTestResult = result;
            this.thisDeepTestModel = model;
            this.DeepTestHeadingText.Text = result.Passed
                ? $"{TabOscilloscope.ModelName(model)} can take a deep capture"
                : $"{TabOscilloscope.ModelName(model)} did not pass every step";
            bool valuesMissing = result.Steps.Count > 0 && result.Steps[0].Outcome == DeepTestOutcome.Failed;
            this.DeepTestIntroText.Text = result.Passed ? "Every step passed."
                : valuesMissing ? (model.IsOwn ? TabOscilloscope.NoValuesOnOwnModel : TabOscilloscope.NoValuesOnShippedModel)
                : "What a step found says what to change - in a model of your own, under \"Deep capture\" in \"Edit my model\".";
            this.CopyDeepTestResultsButton.IsVisible = true;

            // Its next step, right under what it says.
            this.MakeOwnCopyButton.IsVisible = valuesMissing && !model.IsOwn;
            this.EditMyModelFromTestButton.IsVisible = model.IsOwn && !result.Passed;
            this.DeepTestActionsPanel.IsVisible = this.MakeOwnCopyButton.IsVisible || this.EditMyModelFromTestButton.IsVisible;

            string? measured = result.MeasuredBytesPerSecond is double speed ? ScopeModelNumbers.BytesPerSecondText(speed) : null;
            this.UseMeasuredReadSpeedButton.Content = $"Use {measured} as its read speed";
            this.UseMeasuredReadSpeedButton.IsVisible = model.IsOwn && measured != null
                && !string.Equals(measured, model.ReadSpeed.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        private async void OnCopyDeepTestResultsClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisDeepTestResult is not { } result || this.thisDeepTestModel is not { } model)
            {
                return;
            }

            try
            {
                if (TopLevel.GetTopLevel(this)?.Clipboard is { } clipboard)
                {
                    await clipboard.SetTextAsync(DeepCaptureTestWording.ResultsText(
                        TabOscilloscope.ModelName(model), AppConfig.AppDisplayVersionString, this.thisDeepTestWhen, result));
                    this.DeepTestCopiedText.Text = "Copied - paste it into the \"Feedback\" tab";
                }
            }
            catch (Exception ex)
            {
                this.DeepTestCopiedText.Text = "The clipboard could not be used just now - try again";
                Logger.Info($"Copying the deep capture test's results failed - [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // The read speed measured kept in the model of the user's own it was measured on - saved as the editor saves a box, and
        // shown in its box when the editor shows that model.
        // ###########################################################################################
        private void OnUseMeasuredReadSpeedClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisDeepTestResult?.MeasuredBytesPerSecond is not double speed || this.thisDeepTestModel?.Row is not { } row)
            {
                return;
            }

            (string Vendor, string Model) name = (row.Brand.Trim(), row.SeriesOrModel.Trim());
            if (TabOscilloscope.OwnModelNamed(name.Vendor, name.Model) is not { } own)
            {
                return;
            }

            string text = ScopeModelNumbers.BytesPerSecondText(speed);
            this.SaveEditedModel(OscilloscopeModelRules.With(own, copy => OscilloscopeModelValues.Set(copy, ScopeModelFields.ReadSpeedKey, text)), formerName: name);
            this.UseMeasuredReadSpeedButton.IsVisible = false;

            if (this.thisEditedModel is { } edited && OscilloscopeModelRules.IsNamed(own, edited.Vendor, edited.Model))
            {
                foreach (ModelFieldRow field in this.thisModelFieldRows.Where(field => field.Field.Key == ScopeModelFields.ReadSpeedKey))
                {
                    field.Box.Text = text;
                }
            }
        }

        private static string ModelName(OscilloscopeEntry model) => $"{model.Brand.Trim()} {model.SeriesOrModel.Trim()}".Trim();

        private void OnMakeOwnCopyClick(object? sender, RoutedEventArgs e) => this.thisOwnCopyRun = this.MakeOwnCopyAsync();

        private void OnEditMyModelFromTestClick(object? sender, RoutedEventArgs e)
        {
            if (this.GetSelectedOscilloscope() is { IsOwn: true } selected)
            {
                this.ShowModelToEdit(selected.Brand, selected.SeriesOrModel);
            }
        }

        // ###########################################################################################
        // A shipped model's own copy, "<model> (my version)" - the one there already when the user has it - selected on the
        // same session (the editor's refresh keeps it) and opened in "Edit my model", its "Deep capture" values to be typed.
        // ###########################################################################################
        private async Task MakeOwnCopyAsync()
        {
            if (this.thisDeepTestModel is not { IsOwn: false, Row: { } published })
            {
                return;
            }

            if (DataManager.OwnScopeModelsProblem is string notReadable)
            {
                this.DeepTestIntroText.Text = notReadable;
                return;
            }

            string vendor = published.Brand.Trim();
            string name = published.SeriesOrModel.Trim() + OwnOscilloscopeModels.MyVersionSuffix;
            if (TabOscilloscope.OwnModelNamed(vendor, name) is null)
            {
                if (OscilloscopeModelRules.NameProblem(vendor, name, TabOscilloscope.EveryModel()) is string problem)
                {
                    this.DeepTestIntroText.Text = problem;
                    return;
                }

                Task<string?> save = DataManager.SaveOwnScopeModelsAsync(
                    DataManager.OwnScopeModels.Append(OscilloscopeModelRules.CopyOf(published, vendor, name)).ToList());
                this.thisLastModelSave = save;
                this.RefreshModelLists(vendor, name);
                if (await save is string failure)
                {
                    this.DeepTestIntroText.Text = failure;
                    return;
                }
            }
            else
            {
                this.RefreshModelLists(vendor, name);
            }

            this.DeepTestActionsPanel.IsVisible = false;
            this.ShowModelToEdit(vendor, name);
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

            public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
            {
                log("Debug", $"SCPI >> {commandText}");
                byte[] answer = await scope.QueryBinaryBlockAsync(commandText, cancellationToken);
                log("Debug", $"SCPI << {answer.Length:N0} bytes");
                return answer;
            }
        }
    }
}
