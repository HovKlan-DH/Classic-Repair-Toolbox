using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.LogicalTree;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using Handlers.Theming;

namespace ClassicRepairToolbox.Tests.Ui;

// "Test deep capture" on the "Oscilloscope" tab (TabOscilloscope.DeepCaptureTest.cs) over the tab's own session with a
// simulated DS2202A: its steps on the "Test results" screen as they end, every command in the communication log, the results
// to copy - a pass kept for the model as it is, which is what offers a deep capture (owner request, 2026-12-05: "that should be
// mandatory to pass, before "Deep capture" can be run"), and the boxes of the values a failed step is about framed red in "Edit
// my model".
[Collection("HeadlessUi")]
public sealed class TabOscilloscopeDeepCaptureTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public TabOscilloscopeDeepCaptureTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings.json", "{}"));

        string main = MainFiles.Write(
            this.thisWorkspace.Root,
            [new MainFiles.Board("Commodore/C64/250407", "C64", "250407")],
            [DeepModel("Rigol", "DS2000A"), Model("Rigol", "DS1000Z"), Model("Siglent", "SDS1000X-E")]);

        DataManager.LoadFrom(this.thisWorkspace.Root, main, this.OwnModelsFile);
    }

    public void Dispose()
    {
        DataManager.LoadFrom(this.thisWorkspace.Root, "does-not-exist.json");
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings-after.json", "{}"));
        this.thisWorkspace.Dispose();
    }

    private string OwnModelsFile => this.thisWorkspace.Path_("own-oscilloscopes.json");

    private static MainDocument.OscilloscopeRow Model(string brand, string series) => new()
    {
        Brand = brand,
        SeriesOrModel = series,
        Port = "5555",
        Identify = "*IDN?",
        DumpImage = ":DISP:DATA?",
        TimeDivList = "1ms,2ms",
        VoltsDivList = "1V,2V",
    };

    // A DS2000A with its deep capture's values.
    private static MainDocument.OscilloscopeRow DeepModel(string brand, string series)
    {
        MainDocument.OscilloscopeRow model = Model(brand, series);
        model.WaveformReading = "Rigol DS";
        model.MemoryDepths = "14k,140k,1.4M,14M,56M";
        model.FastestSampleRate = "2GSa/s";
        model.PointsPerRead = "250k";
        return RigolDsCommands.Filled(model);
    }

    private static void Leave(TextBox box) => box.RaiseEvent(new FocusChangedEventArgs(InputElement.LostFocusEvent));

    private static void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

    // The tab on `vendor` `model`, a "session" with `scope` - host and port typed first, as their change ends a session.
    private static TabOscilloscope TabConnectedTo(IScopeClient scope, string vendor, string model)
    {
        var tab = new TabOscilloscope();
        tab.VendorComboBox.SelectedItem = vendor;
        tab.SeriesOrModelComboBox.SelectedItem = model;
        tab.HostTextBox.Text = "192.0.2.10";
        tab.PortTextBox.Text = "5555";
        Dispatcher.UIThread.RunJobs();
        tab.UseConnectedClientForTests(scope);
        return tab;
    }

    // ###########################################################################################
    // FOR EVERYBODY since 2026-12-03 (owner request: "please do enable this functionality for all"), no padlock anywhere: "Test deep
    // capture", its screen's tab, and the editor's section with its own button.
    // ###########################################################################################
    [Fact]
    public void Deep_capture_is_there_for_everybody()
    {
        UiTest.Run(() =>
        {
            var tab = new TabOscilloscope();
            var window = new Window { Content = tab, Width = 1200, Height = 900 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Assert.True(tab.TestDeepCaptureButton.IsVisible);
            Assert.True(tab.TestResultsTabButton.IsVisible);
            Assert.DoesNotContain(tab.GetLogicalDescendants().OfType<TextBlock>(), text => text.Classes.Contains("AdminLock"));

            // With no scope connected there is nothing to test.
            Assert.False(tab.TestDeepCaptureButton.IsEnabled);
            Assert.False(tab.ModelTestDeepCaptureButtonForTests.IsEnabled);
            window.Close();
        });
    }

    // ###########################################################################################
    // THE EDITOR'S "Deep capture" SECTION (owner request, 2026-12-03): the values gathered under their heading, the commands a deep
    // capture sends under one after them, the way of reading chosen from a list, "Try it" where the scope can be asked - and forcing a
    // trigger up among the commands. Where each is found is the Wiki's, behind its "Learn more" (owner request, 2026-12-04: "instead of
    // having so much text in the UI").
    // ###########################################################################################
    [Fact]
    public async Task The_editor_s_deep_capture_values_are_explained_chosen_and_tried_on_the_scope()
    {
        await UiTest.RunAsync(async () =>
        {
            MainDocument.OscilloscopeRow own = DeepModel("Rigol", "My scope");
            own.WaveformReading = null;
            Assert.Null(await DataManager.SaveOwnScopeModelsAsync([own]));

            var rigol = new SimulatedRigol();
            TabOscilloscope tab = TabConnectedTo(rigol, own.Brand, own.SeriesOrModel);
            var window = new Window { Content = tab, Width = 1400, Height = 1000 };
            window.Show();
            tab.ShowModelToEdit(own.Brand, own.SeriesOrModel);
            Dispatcher.UIThread.RunJobs();

            string[] said = tab.GetLogicalDescendants().OfType<TextBlock>().Select(BoldRuns.TextOf).ToArray();
            // The scope's part, then a deep capture's: its values, its trigger commands - forcing a trigger the first - its other commands.
            int deep = Array.IndexOf(said, "Deep capture");
            Assert.True(deep > Array.IndexOf(said, "Steps"));
            Assert.True(Array.IndexOf(said, "Steps") > Array.IndexOf(said, "Commands"));
            Assert.True(Array.IndexOf(said, "Values") > deep);
            Assert.True(Array.IndexOf(said, "Trigger commands") > Array.IndexOf(said, "Values"));
            Assert.InRange(Array.IndexOf(said, "Force trigger"), Array.IndexOf(said, "Trigger commands"), Array.IndexOf(said, "Capture commands"));
            Assert.DoesNotContain(said, line => line.StartsWith("Where to find it:", StringComparison.Ordinal));

            // The divisions across and the read speed are no values of a model - "Test deep capture" measures them (2026-12-05).
            Assert.DoesNotContain(said, line => line is "X-axis divisions" or "Read speed");

            // Nothing can be asked before CRT knows how.
            await tab.TryModelValueAsync(ScopeModelFields.DepthsKey);
            Assert.Equal((DeepValueTrial.NoFamily, false), tab.ReplyShownForTests(ScopeModelFields.DepthsKey));

            // Every way of reading CRT knows, Rigol's first (2026-12-20: the other makers' came).
            Assert.Equal([TabOscilloscope.NoFamilyChosen, .. WaveformFamilies.All], tab.FamilyChoiceForTests.Items.Cast<string>());
            Assert.Equal("Rigol DS", WaveformFamilies.All[0]);
            Assert.Equal(TabOscilloscope.NoFamilyChosen, tab.FamilyChoiceForTests.SelectedItem);
            tab.FamilyChoiceForTests.SelectedItem = "Rigol DS";
            await tab.LastModelSaveForTests;
            Assert.Equal("Rigol DS", DataManager.OwnScopeModels.Single().WaveformReading);

            await tab.TryModelValueAsync(ScopeModelFields.FamilyKey);
            Assert.True(tab.ReplyShownForTests(ScopeModelFields.FamilyKey)!.Value.Worked);
            await tab.TryModelValueAsync(ScopeModelFields.DepthsKey);
            Assert.True(tab.ReplyShownForTests(ScopeModelFields.DepthsKey)!.Value.Worked, tab.ReplyShownForTests(ScopeModelFields.DepthsKey)!.Value.Text);
            Assert.Equal("56000000", rigol.State[":ACQuire:MDEPth?"]);

            // Tried, nothing was filled in - and "Try it" frames its box.
            Assert.Equal("14k,140k,1.4M,14M,56M", DataManager.OwnScopeModels.Single().MemoryDepths);
            Assert.True(tab.TrialMarkForTests(ScopeModelFields.DepthsKey));

            // Cleared again: no deep capture.
            tab.FamilyChoiceForTests.SelectedItem = TabOscilloscope.NoFamilyChosen;
            await tab.LastModelSaveForTests;
            Assert.True(string.IsNullOrEmpty(DataManager.OwnScopeModels.Single().WaveformReading));
            window.Close();
        });
    }

    private static async Task TestAsync(TabOscilloscope tab)
    {
        Click(tab.TestDeepCaptureButton);
        await tab.DeepTestRunForTests;
        Dispatcher.UIThread.RunJobs();
    }

    // ###########################################################################################
    // *** "TEST DEEP CAPTURE" HAS A LIMIT OF ITS OWN (code review, 2026-12-07). *** It ran under the session's 30 seconds for any work,
    // while its capture may wait up to a minute for the memory to fill (DeepMemoryReader.MostFillSeconds) - some 28 s of it alone at
    // 2 s/div on a 14-division screen - so the session ended "timed out" and the test could never pass there. Its limit is the
    // session's and that minute. Here the session's is a second, and at 100 ms/div the memory takes 1.4 s to fill.
    // ###########################################################################################
    [Fact]
    public async Task Test_deep_capture_may_wait_longer_than_other_work_on_the_session_for_the_memory_to_fill()
    {
        await UiTest.RunAsync(async () =>
        {
            var rigol = new SimulatedRigol { ScreenTimeStep = "1e-03" };
            rigol.State[":TIMebase:SCALe?"] = "1.000000e-01";
            TabOscilloscope tab = TabConnectedTo(rigol, "Rigol", "DS2000A");
            tab.SessionLimitForTests = TimeSpan.FromSeconds(1);

            await TestAsync(tab);

            Assert.Equal(DeepCaptureTest.Steps, tab.TestRowsForTests.Select(row => row.Name));
            Assert.All(tab.TestRowsForTests, row => Assert.True(row.IsPassed, $"{row.Name}: {row.Detail}"));
            Assert.True(tab.IsSessionEstablishedForTests);
        });
    }

    [Fact]
    public async Task Test_deep_capture_shows_each_step_on_its_screen_and_offers_the_results()
    {
        await UiTest.RunAsync(async () =>
        {
            var rigol = new SimulatedRigol();
            TabOscilloscope tab = TabConnectedTo(rigol, "Rigol", "DS2000A");
            tab.StartRecordingOutputLinesForTests();

            // No deep capture before the test passed on it.
            Assert.Null(((IBaselineScope)tab).DeepCapture);

            await TestAsync(tab);

            Assert.Equal(OscilloscopeScreen.TestResults, tab.ScreenShown);
            Assert.True(tab.TestResultsPanel.IsVisible);
            Assert.False(tab.CommunicationLogPanel.IsVisible);
            Assert.Contains("Selected", tab.TestResultsTabButton.Classes);
            Assert.Equal(DeepCaptureTest.Steps, tab.TestRowsForTests.Select(row => row.Name));
            Assert.All(tab.TestRowsForTests, row => Assert.True(row.IsPassed, $"{row.Name}: {row.Detail}"));
            Assert.Equal("Rigol DS2000A can take a deep capture", tab.TestResultsHeadingForTests);
            Assert.Equal(TabOscilloscope.DeepCaptureNowOffered, tab.TestResultsIntroForTests);
            Assert.True(tab.CopyTestResultsButton.IsVisible);
            Assert.False(tab.TestResultsActionsPanel.IsVisible);

            // What it measured kept for the model as it is - and now a deep capture is offered, with it. (The tab times the read by
            // the real clock, so the speed is this machine's, not the simulated scope's 200 KB/s.)
            DeepCaptureTestPass pass = UserSettings.DeepCaptureTestPassed("Rigol", "DS2000A")!;
            Assert.Equal(14, pass.ScreenDivisions);
            Assert.True(pass.ReadBytesPerSecond > 0);
            Assert.Equal((14, pass.ReadBytesPerSecond), (((IBaselineScope)tab).DeepCapture!.ScreenDivisions, ((IBaselineScope)tab).DeepCapture!.ReadBytesPerSecond));

            // Every command in the communication log, as the tab's own are.
            Assert.Contains(tab.RecordedOutputLinesForTests, line => line.EndsWith("SCPI >> :ACQuire:MDEPth?", StringComparison.Ordinal));
            Assert.True(rigol.Running);
        });
    }

    // A step that fails frames the boxes it is about red in "Edit my model" - kept with the model, so the editor shows them when it
    // opens on it - and nothing is passed.
    [Fact]
    public async Task A_failed_step_frames_its_boxes_red_in_the_editor()
    {
        await UiTest.RunAsync(async () =>
        {
            MainDocument.OscilloscopeRow own = DeepModel("Rigol", "My scope");
            own.MemoryDepths = "14k,140k,1.4M,14M,56M,112M";
            Assert.Null(await DataManager.SaveOwnScopeModelsAsync([own]));
            TabOscilloscope tab = TabConnectedTo(new SimulatedRigol(), "Rigol", "My scope");

            await TestAsync(tab);

            Assert.Contains(tab.TestRowsForTests, row => row.Name == DeepCaptureTest.DepthsStep && row.IsFailed);
            Assert.Equal(TabOscilloscope.FailedOnOwnModel, tab.TestResultsIntroForTests);
            Assert.True(tab.EditMyModelFromTestButton.IsVisible);
            Assert.Null(UserSettings.DeepCaptureTestPassed("Rigol", "My scope"));

            Click(tab.EditMyModelFromTestButton);
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(OscilloscopeScreen.ModelEditor, tab.ScreenShown);
            Assert.False(tab.TrialMarkForTests(ScopeModelFields.DepthsKey));
            Assert.Null(tab.TrialMarkForTests(ScopeModelFields.SampleRateKey));

            // The box changed: its frame goes, and stays gone when the editor shows the model again.
            (TextBox depths, _) = tab.FieldForTests(ScopeModelFields.DepthsKey);
            depths.Text = "14k,140k,1.4M,14M,56M";
            Leave(depths);
            await tab.LastModelSaveForTests;
            Assert.Null(tab.TrialMarkForTests(ScopeModelFields.DepthsKey));
            tab.ShowModelToEdit("Rigol", "My scope");
            Assert.Null(tab.TrialMarkForTests(ScopeModelFields.DepthsKey));
        });
    }

    // ###########################################################################################
    // THE PASS IS OF THE MODEL AS IT WAS TESTED (owner request, 2026-12-05): a value of it changed in "Edit my model" takes the deep
    // capture away until it is tested again; a new name keeps it.
    // ###########################################################################################
    [Fact]
    public async Task A_value_changed_since_the_test_passed_asks_for_it_again()
    {
        await UiTest.RunAsync(async () =>
        {
            Assert.Null(await DataManager.SaveOwnScopeModelsAsync([DeepModel("Rigol", "My scope")]));
            TabOscilloscope tab = TabConnectedTo(new SimulatedRigol(), "Rigol", "My scope");

            await TestAsync(tab);
            Assert.NotNull(((IBaselineScope)tab).DeepCapture);

            tab.ShowModelToEdit("Rigol", "My scope");
            tab.ModelNameTextBox.Text = "My DS2202A";
            Leave(tab.ModelNameTextBox);
            await tab.LastModelSaveForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.NotNull(UserSettings.DeepCaptureTestPassed("Rigol", "My DS2202A"));
            Assert.NotNull(((IBaselineScope)tab).DeepCapture);

            (TextBox points, _) = tab.FieldForTests(ScopeModelFields.PointsPerReadKey);
            points.Text = "125k";
            Leave(points);
            await tab.LastModelSaveForTests;
            Dispatcher.UIThread.RunJobs();
            Assert.Null(((IBaselineScope)tab).DeepCapture);
        });
    }

    // A model without the deep capture's values: said, and nothing sent to the scope.
    [Fact]
    public async Task A_model_without_the_values_sends_nothing_and_says_what_is_missing()
    {
        await UiTest.RunAsync(async () =>
        {
            var rigol = new SimulatedRigol();
            TabOscilloscope tab = TabConnectedTo(rigol, "Siglent", "SDS1000X-E");

            await TestAsync(tab);

            TestStepRow first = tab.TestRowsForTests[0];
            Assert.True(first.IsFailed);
            Assert.Contains("No way of reading its trace is chosen.", first.Detail);
            Assert.All(tab.TestRowsForTests.Skip(1), row => Assert.False(row.IsPassed || row.IsFailed));
            Assert.Equal("Siglent SDS1000X-E did not pass every step", tab.TestResultsHeadingForTests);
            Assert.Empty(rigol.Sent);
        });
    }

    // ###########################################################################################
    // A SHIPPED MODEL WITHOUT THE VALUES (owner request, 2026-12-01: "there should be a button link for that, as it is not
    // clear"): the screen says so and offers its own copy - made as "<model> (my version)" on the same session, opened in
    // "Edit my model" with its "Deep capture" boxes to fill in, and offered as an update of the shipped model.
    // ###########################################################################################
    [Fact]
    public async Task A_shipped_model_without_the_values_offers_its_own_copy_opened_in_the_editor()
    {
        await UiTest.RunAsync(async () =>
        {
            var rigol = new SimulatedRigol();
            TabOscilloscope tab = TabConnectedTo(rigol, "Rigol", "DS1000Z");

            await TestAsync(tab);

            Assert.True(tab.TestResultsActionsPanel.IsVisible);
            Assert.True(tab.MakeOwnCopyButton.IsVisible);
            Assert.False(tab.EditMyModelFromTestButton.IsVisible);
            Assert.Equal(TabOscilloscope.NoValuesOnShippedModel, tab.TestResultsIntroForTests);

            Click(tab.MakeOwnCopyButton);
            await tab.OwnCopyRunForTests;
            Dispatcher.UIThread.RunJobs();

            // The copy made and opened - its values the shipped one's, none of a deep capture until they are typed.
            MainDocument.OscilloscopeRow mine = Assert.Single(DataTreeJson.ReadMain(File.ReadAllText(this.OwnModelsFile)).Oscilloscopes);
            Assert.Equal("DS1000Z (my version)", mine.SeriesOrModel);
            Assert.Null(mine.WaveformReading);
            Assert.Equal(("Rigol", "DS1000Z (my version)"), tab.EditedModelForTests);
            Assert.Equal("An update of the published Rigol DS1000Z", tab.SubmitModelAsComboBox.SelectedItem);
            Assert.False(tab.TestResultsActionsPanel.IsVisible);
            Assert.True(tab.IsSessionEstablishedForTests);

            // The boxes framed as the test left them on the shipped model - here the way of reading, chosen from its list.
            Assert.False(tab.TrialMarkForTests(ScopeModelFields.FamilyKey));
            Assert.Contains("TrialFailed", tab.FamilyChoiceForTests.Classes);
        });
    }

    // A model of the user's own without the values: "Edit my model" opens it, its "Deep capture" boxes saying where each
    // value comes from.
    [Fact]
    public async Task An_own_model_without_the_values_offers_Edit_my_model()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = TabConnectedTo(new SimulatedRigol(), "Rigol", "DS1000Z");
            Click(tab.ScopeNotListedButton);
            tab.NewModelNameTextBox.Text = "DS1054Z";
            await tab.CreateModelAsync();
            tab.UseConnectedClientForTests(new SimulatedRigol());

            await TestAsync(tab);

            Assert.True(tab.EditMyModelFromTestButton.IsVisible);
            Assert.False(tab.MakeOwnCopyButton.IsVisible);
            Assert.Equal(TabOscilloscope.NoValuesOnOwnModel, tab.TestResultsIntroForTests);

            Click(tab.EditMyModelFromTestButton);
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(("Rigol", "DS1054Z"), tab.EditedModelForTests);
            Assert.Contains(tab.ModelFieldsPanel.GetLogicalDescendants().OfType<TextBlock>(), block => block.Text == TabOscilloscope.DeepCaptureIntro[0]);
            Assert.False(tab.TrialMarkForTests(ScopeModelFields.DepthsKey));
        });
    }
}
