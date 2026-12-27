using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // The screens of the strip over the "Oscilloscope" tab's right side.
    public enum OscilloscopeScreen
    {
        ModelEditor,
        TestResults,
        CommunicationLog,
        Collections,
    }

    // One step of a test as the "Test results" screen shows it: a mark - Font Awesome's check, cross or dash - its name and
    // what it found.
    public sealed class TestStepRow
    {
        public TestStepRow(TestStep step)
        {
            this.Name = step.Name;
            this.Detail = step.Detail;
            this.IsPassed = step.Outcome == TestOutcome.Passed;
            this.IsFailed = step.Outcome == TestOutcome.Failed;
            this.Mark = step.Outcome switch
            {
                TestOutcome.Passed => "",
                TestOutcome.Failed => "",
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
    // TabOscilloscope.TestResults.cs - "TEST RESULTS" (owner request, 2026-12-05: "when I run the "Run full test suite", then I
    // want the same UI look as when running the "Test deep capture". I should of course be able to switch to the "Communication
    // log" and see all the details, but I want this UI where I can see each step pass or fail. Also, and this goes for both - if
    // there are any errors, I want the problematic fields to highlight in "Edit my model""): ONE screen of the strip for the test
    // run last - "Run full test suite" (a step per command of the model's "Oscilloscope" part, SuiteSteps) or "Test deep capture"
    // (DeepCaptureTest's steps) - each step as it ends, "Copy results" for the "Feedback" tab, and the way to the values.
    //
    // WHAT A TEST SAID OF THE MODEL'S VALUES IS KEPT WITH THE MODEL'S NAME (thisTestMarks): each box it judged framed green or
    // red in "Edit my model" whenever the editor shows that model - opened after the test, or the model's own copy made by "Make
    // my own copy" - until the box changes or another test runs. "Try it" changes a box's frame there too.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        internal const string TestResultsIntro =
            "\"Run full test suite\" and \"Test deep capture\", on the left, show each of their steps here as it ends - what was " +
            "sent, what the scope answered, and whether it passed. Every command is in the \"Communication log\" too.";

        internal const string FullTestSuite = "Run full test suite";

        internal const string SuiteRunningIntro =
            "Each command of the model's \"Oscilloscope\" part in turn. The scope's settings change while it runs, and CRT puts " +
            "the trigger back as it found it.";

        internal const string NotTried = "Not tried - the test stopped at the step before.";

        internal const string FailedOnOwnModel =
            "A step in red says what went wrong, and its box is framed red in \"Edit my model\" - change it there and test again.";

        internal const string FailedOnShippedModel =
            "A step in red says what went wrong. A shipped model is not yours to change here - press \"Make my own copy\", and " +
            "its boxes are framed in \"Edit my model\" as this test left them.";

        private readonly ObservableCollection<TestStepRow> thisTestRows = new();

        // The test shown: which, the model, when, its steps as they ended, and - once it ended - whether it passed.
        private sealed class TestRunShown
        {
            public required string Test { get; init; }

            public required OscilloscopeEntry Model { get; init; }

            public required DateTime When { get; init; }

            public List<TestStep> Steps { get; } = new();

            public bool? Passed { get; set; }
        }

        private TestRunShown? thisTestShown;

        // What the last test said of the values of the model it ran on, by ScopeModelFields key: true through, false not.
        private (string Vendor, string Model, Dictionary<string, bool> Marks)? thisTestMarks;

        // "Run full test suite" under way - a test waits for it.
        private Task thisSuiteRun = Task.CompletedTask;

        internal Task SuiteRunForTests => this.thisSuiteRun;

        internal ObservableCollection<TestStepRow> TestRowsForTests => this.thisTestRows;

        internal bool IsTestResultsShown => this.TestResultsPanel.IsVisible;

        internal string TestResultsHeadingForTests => this.TestResultsHeadingText.Text ?? string.Empty;

        internal string TestResultsIntroForTests => this.TestResultsIntroText.Text ?? string.Empty;

        private void InitializeTestResults()
        {
            this.TestResultsStepsList.ItemsSource = this.thisTestRows;
            this.TestResultsHeadingText.Text = "No test run yet";
            this.TestResultsIntroText.Text = TabOscilloscope.TestResultsIntro;
        }

        // ###########################################################################################
        // A test starting on `model`: the screen shown and emptied, and what the last test said of the values gone.
        // ###########################################################################################
        private void BeginTestResults(string test, OscilloscopeEntry model, string heading, string intro)
        {
            this.ShowOutputTab(OscilloscopeScreen.TestResults);
            this.thisTestRows.Clear();
            this.thisTestShown = new TestRunShown { Test = test, Model = model, When = DateTime.Now };
            this.TestResultsHeadingText.Text = heading;
            this.TestResultsIntroText.Text = intro;
            this.CopyTestResultsButton.IsVisible = false;
            this.TestResultsCopiedText.Text = string.Empty;
            this.TestResultsActionsPanel.IsVisible = false;
            this.StartTestMarks(model.Brand, model.SeriesOrModel);
        }

        // A test on the model named so begins: what the last one said of the values goes.
        private void StartTestMarks(string vendor, string model)
        {
            this.thisTestMarks = (vendor.Trim(), model.Trim(), new Dictionary<string, bool>(StringComparer.Ordinal));
            this.ClearTrialMarks();
        }

        // A step as it ended - from any thread, shown on the UI thread, and only for the test it belongs to.
        private void AddTestStep(TestStep step)
        {
            TestRunShown? run = this.thisTestShown;

            void Add()
            {
                if (run is not null && ReferenceEquals(run, this.thisTestShown))
                {
                    run.Steps.Add(step);
                    this.thisTestRows.Add(new TestStepRow(step));
                }
            }

            if (Dispatcher.UIThread.CheckAccess())
            {
                Add();
            }
            else
            {
                Dispatcher.UIThread.Post(Add);
            }
        }

        // ###########################################################################################
        // The test's end: what it says, its results to copy, and its next step - "Make my own copy" of a shipped model, "Edit my
        // model" of the user's own - when it did not pass.
        // ###########################################################################################
        private void EndTestResults(bool passed, string heading, string intro)
        {
            if (this.thisTestShown is not { } run)
            {
                return;
            }

            run.Passed = passed;
            this.TestResultsHeadingText.Text = heading;
            this.TestResultsIntroText.Text = intro;
            this.CopyTestResultsButton.IsVisible = true;

            this.MakeOwnCopyButton.IsVisible = !passed && !run.Model.IsOwn;
            this.EditMyModelFromTestButton.IsVisible = !passed && run.Model.IsOwn;
            this.TestResultsActionsPanel.IsVisible = this.MakeOwnCopyButton.IsVisible || this.EditMyModelFromTestButton.IsVisible;
        }

        private async void OnCopyTestResultsClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisTestShown is not { Passed: bool passed } run)
            {
                return;
            }

            try
            {
                if (TopLevel.GetTopLevel(this)?.Clipboard is { } clipboard)
                {
                    await clipboard.SetTextAsync(DeepCaptureTestWording.ResultsText(
                        run.Test, TabOscilloscope.ModelName(run.Model), AppConfig.AppDisplayVersionString, run.When, run.Steps, passed));
                    this.TestResultsCopiedText.Text = "Copied - paste it into the \"Feedback\" tab";
                }
            }
            catch (Exception ex)
            {
                this.TestResultsCopiedText.Text = "The clipboard could not be used just now - try again";
                Logger.Info($"Copying the test's results failed - [{ex.Message}]");
            }
        }

        private static string ModelName(OscilloscopeEntry model) => $"{model.Brand.Trim()} {model.SeriesOrModel.Trim()}".Trim();

        private void OnMakeOwnCopyClick(object? sender, RoutedEventArgs e) => this.thisOwnCopyRun = this.MakeOwnCopyAsync();

        // "Edit my model" on the model tested, its first box framed red brought into view.
        private void OnEditMyModelFromTestClick(object? sender, RoutedEventArgs e)
        {
            if (this.GetSelectedOscilloscope() is { IsOwn: true } selected)
            {
                this.ShowModelToEdit(selected.Brand, selected.SeriesOrModel);
                this.BringFirstFailedBoxIntoView();
            }
        }

        // ###########################################################################################
        // "Run full test suite": every palette of the suite in turn over the tab's session, each a step on the "Test results"
        // screen, each command's box framed in "Edit my model" - guarded as a whole, a click having no caller to tell.
        // ###########################################################################################
        private void OnRunFullTestSuiteClick(object? sender, RoutedEventArgs e) => this.thisSuiteRun = this.RunFullTestSuiteAsync();

        private async Task RunFullTestSuiteAsync()
        {
            if (this.GetSelectedOscilloscope() is not { } selected)
            {
                return;
            }

            string name = TabOscilloscope.ModelName(selected);
            this.BeginTestResults(TabOscilloscope.FullTestSuite, selected, $"Running the full test suite on {name}", TabOscilloscope.SuiteRunningIntro);
            var steps = new SuiteSteps(this.AddTestStep);
            bool ended = false;

            try
            {
                this.thisMarkingSuite = true;
                this.AppendOutputLine("---", TabOscilloscope.FullTestSuite);

                await this.RunWithEstablishedOscilloscopeSessionAsync(async (scopeClient, model, cancellationToken) =>
                {
                    await this.RunSuitePalettesAsync(
                        scopeClient, model, ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder(), cancellationToken, steps);
                    ended = true;

                    // Every step went through - what "Submit this model" tells the administrator of the model as it was run
                    // (TabOscilloscope.ModelSubmit.cs).
                    if (!steps.AnyFailed)
                    {
                        this.NoteSuitePassed(model);
                    }
                },
                System.Threading.CancellationToken.None);
            }
            catch (Exception ex)
            {
                Logger.Critical($"Run full test suite failed - [{ex}]");
                this.AppendOutputLine("Critical", $"Oscilloscope action failed: {ex.Message}");
            }
            finally
            {
                this.thisMarkingSuite = false;
            }

            // After the steps the pool posted, so it lands under them.
            bool passed = ended && !steps.AnyFailed;
            await Dispatcher.UIThread.InvokeAsync(() => this.EndTestResults(
                passed,
                passed ? $"{name} passed the full test suite"
                    : steps.Count == 0 ? $"The full test suite on {name} did not start"
                    : $"{name} did not pass every step",
                passed ? "Every step passed."
                    : steps.Count == 0 ? "The communication log says why."
                    : selected.IsOwn ? TabOscilloscope.FailedOnOwnModel : TabOscilloscope.FailedOnShippedModel));
        }

        // ###########################################################################################
        // A command's box framed by what the test running found - from any thread. Kept with the model's name, so the editor
        // frames it whenever it shows that model (ShowTestMarks); a command failed once stays red for the run.
        // ###########################################################################################
        private void NoteTestMark(string key, bool worked)
        {
            void Note()
            {
                if (this.thisTestMarks is not { } marks)
                {
                    return;
                }

                bool now = worked && (!marks.Marks.TryGetValue(key, out bool before) || before);
                marks.Marks[key] = now;

                if (this.IsEditorShowing(marks.Vendor, marks.Model))
                {
                    foreach (ModelFieldRow row in this.thisModelFieldRows.Where(row => row.Field.Key == key))
                    {
                        TabOscilloscope.ShowTrialMark(row, now);
                    }
                }
            }

            if (Dispatcher.UIThread.CheckAccess())
            {
                Note();
            }
            else
            {
                Dispatcher.UIThread.Post(Note);
            }
        }

        // A box framed by "Try it", or its frame taken away as it changes - and what the last test said of it with it.
        private void FrameRow(ModelFieldRow row, bool? worked)
        {
            TabOscilloscope.ShowTrialMark(row, worked);

            if (this.thisTestMarks is { } marks && this.IsEditorShowing(marks.Vendor, marks.Model))
            {
                if (worked is bool said)
                {
                    marks.Marks[row.Field.Key] = said;
                }
                else
                {
                    marks.Marks.Remove(row.Field.Key);
                }
            }
        }

        // The frames the last test left on the model the editor now shows.
        private void ShowTestMarks()
        {
            if (this.thisTestMarks is not { } marks || !this.IsEditorShowing(marks.Vendor, marks.Model))
            {
                return;
            }

            foreach (ModelFieldRow row in this.thisModelFieldRows)
            {
                if (marks.Marks.TryGetValue(row.Field.Key, out bool worked))
                {
                    TabOscilloscope.ShowTrialMark(row, worked);
                }
            }
        }

        // What the last test said of a model, now said of it under another name - renamed, or its own copy made.
        private void MoveTestMarks(string fromVendor, string fromModel, string toVendor, string toModel)
        {
            if (this.thisTestMarks is { } marks &&
                string.Equals(marks.Vendor, fromVendor.Trim(), StringComparison.OrdinalIgnoreCase) &&
                string.Equals(marks.Model, fromModel.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                this.thisTestMarks = (toVendor.Trim(), toModel.Trim(), marks.Marks);
            }
        }

        private bool IsEditorShowing(string vendor, string model) =>
            this.thisEditedModel is { } edited &&
            string.Equals(edited.Vendor, vendor, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(edited.Model, model, StringComparison.OrdinalIgnoreCase);

        // The first box framed red brought into view, once the editor has been laid out.
        private void BringFirstFailedBoxIntoView()
        {
            if (this.thisModelFieldRows.FirstOrDefault(row => row.Box.Classes.Contains("TrialFailed")) is not { } first)
            {
                return;
            }

            Control target = first.Choice is { IsVisible: true } choice ? choice : first.Box;
            Dispatcher.UIThread.Post(() => target.BringIntoView(), DispatcherPriority.Loaded);
        }

        // How a value's box is framed now, by its key - true green, false red, null none. For the tests.
        internal bool? TrialMarkForTests(string key) =>
            this.thisModelFieldRows.Single(row => row.Field.Key == key).Box.Classes switch
            {
                var classes when classes.Contains("TrialPassed") => true,
                var classes when classes.Contains("TrialFailed") => false,
                _ => null,
            };

        // ###########################################################################################
        // What a palette did, as a step says it: whether the scope took it, and what its main command sent or got back.
        // ###########################################################################################
        private sealed record PaletteOutcome(bool Taken, string Said);

        // ###########################################################################################
        // "Run full test suite"'s steps - one per palette, by the label of its first command, as the editor names it: through,
        // refused, passed over and why, or, after the step it stopped at, not tried. Called from the suite's thread.
        // ###########################################################################################
        private sealed class SuiteSteps(Action<TestStep> said)
        {
            private readonly HashSet<ScopeCommandPalette> thisSaid = new();
            private int thisCount;
            private volatile bool thisAnyFailed;

            public bool AnyFailed => this.thisAnyFailed;

            public int Count => this.thisCount;

            public static string NameOf(ScopeCommandPalette palette) =>
                ScopeModelFields.Of(ScopeCommandPaletteDefinitions.GetCommands(palette)[0]).Label;

            public void Skip(ScopeCommandPalette palette, string why) => this.Say(palette, TestOutcome.Skipped, why);

            // The palette run, said as it ended - its exception said and thrown on.
            public async Task RunAsync(ScopeCommandPalette palette, Func<Task<PaletteOutcome>> run)
            {
                PaletteOutcome outcome;

                try
                {
                    outcome = await run().ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    this.Say(palette, TestOutcome.Failed, ex is OperationCanceledException ? "The scope did not answer in time." : ex.Message);
                    throw;
                }

                this.Say(palette, outcome.Taken ? TestOutcome.Passed : TestOutcome.Failed, outcome.Said);
            }

            // Every palette of `palettes` not said yet, as not tried.
            public void SayNotTried(IEnumerable<ScopeCommandPalette> palettes)
            {
                foreach (ScopeCommandPalette palette in palettes.Where(palette => !this.thisSaid.Contains(palette)).ToList())
                {
                    this.Say(palette, TestOutcome.Skipped, TabOscilloscope.NotTried);
                }
            }

            private void Say(ScopeCommandPalette palette, TestOutcome outcome, string detail)
            {
                if (!this.thisSaid.Add(palette))
                {
                    return;
                }

                this.thisCount++;
                if (outcome == TestOutcome.Failed)
                {
                    this.thisAnyFailed = true;
                }

                said(new TestStep(SuiteSteps.NameOf(palette), outcome, detail));
            }
        }
    }
}
