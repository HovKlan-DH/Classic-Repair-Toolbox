using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.LogicalTree;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// "Test deep capture" on the "Oscilloscope" tab (TabOscilloscope.DeepCaptureTest.cs) over the tab's own session with a
// simulated DS2202A: its steps on the "Deep capture test" screen as they end, every command in the communication log, the
// results to copy - and, for a model of the user's own, the read speed measured kept in it.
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

    // A DS2000A with its deep capture's values - a read speed the test will not measure, so it offers its own.
    private static MainDocument.OscilloscopeRow DeepModel(string brand, string series)
    {
        MainDocument.OscilloscopeRow model = Model(brand, series);
        model.WaveformReading = "Rigol DS";
        model.MemoryDepths = "14k,140k,1.4M,14M,56M";
        model.ScreenDivisions = "14";
        model.FastestSampleRate = "2GSa/s";
        model.PointsPerRead = "250k";
        model.ReadSpeed = "1KB/s";
        model.ForceTrigger = ":TFORce";
        return model;
    }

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

        // Deep capture is the administrator's alone.
        tab.UseAdministrator(true);
        return tab;
    }

    // ###########################################################################################
    // DEEP CAPTURE IS THE ADMINISTRATOR'S ALONE, FOR NOW (owner request, 2026-12-02: "only support it for my login, including
    // not showing the "Deep capture test" tab"): nothing of it for anybody else - the button, its screen's tab, the editor's
    // section - and each with the padlock for the administrator.
    // ###########################################################################################
    [Fact]
    public void Deep_capture_is_shown_to_the_administrator_alone_with_the_padlock()
    {
        UiTest.Run(() =>
        {
            var tab = new TabOscilloscope();
            Control[] everything =
                [tab.TestDeepCaptureButton, tab.DeepCaptureTestTabButton, .. tab.DeepCaptureControlsForTests];

            // The heading, the intro and a box per value.
            Assert.Equal(2 + ScopeModelFields.All.Count(field => field.Kind == ScopeModelFieldKind.DeepCapture), tab.DeepCaptureControlsForTests.Count);
            Assert.All(everything, control => Assert.False(control.IsVisible));

            tab.UseAdministrator(true);

            Assert.All(everything, control => Assert.True(control.IsVisible));
            Assert.All(
                [tab.TestDeepCaptureButton, tab.DeepCaptureTestTabButton, tab.DeepCaptureControlsForTests[0]],
                control => Assert.Single(control.GetLogicalDescendants().OfType<TextBlock>(), text => text.Classes.Contains("AdminLock")));

            // With no scope connected the button is off, and its words say so.
            var window = new Window { Content = tab, Width = 1200, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();
            Assert.False(tab.TestDeepCaptureButton.IsEnabled);
            Assert.True(((StackPanel)tab.TestDeepCaptureButton.Content!).Opacity < 1);
            window.Close();

            // Signed out with its screen shown: the screen goes with its tab.
            tab.ShowOutputTab(OscilloscopeScreen.DeepCaptureTest);
            tab.UseAdministrator(false);

            Assert.All(everything, control => Assert.False(control.IsVisible));
            Assert.False(tab.DeepTestPanel.IsVisible);
            Assert.True(tab.OutputTextBox.IsVisible);
        });
    }

    private static async Task TestAsync(TabOscilloscope tab)
    {
        Click(tab.TestDeepCaptureButton);
        await tab.DeepTestRunForTests;
        Dispatcher.UIThread.RunJobs();
    }

    [Fact]
    public async Task Test_deep_capture_shows_each_step_on_its_screen_and_offers_the_results()
    {
        await UiTest.RunAsync(async () =>
        {
            var rigol = new SimulatedRigol();
            TabOscilloscope tab = TabConnectedTo(rigol, "Rigol", "DS2000A");
            tab.StartRecordingOutputLinesForTests();

            await TestAsync(tab);

            Assert.True(tab.DeepTestPanel.IsVisible);
            Assert.False(tab.OutputTextBox.IsVisible);
            Assert.Contains("Selected", tab.DeepCaptureTestTabButton.Classes);
            Assert.Equal(DeepCaptureTest.Steps, tab.DeepTestRowsForTests.Select(row => row.Name));
            Assert.All(tab.DeepTestRowsForTests, row => Assert.True(row.IsPassed, $"{row.Name}: {row.Detail}"));
            Assert.Equal("Rigol DS2000A can take a deep capture", tab.DeepTestHeadingText.Text);
            Assert.True(tab.CopyDeepTestResultsButton.IsVisible);

            // A shipped model is not the user's to change: no read speed offered.
            Assert.False(tab.UseMeasuredReadSpeedButton.IsVisible);

            // Every command in the communication log, as the tab's own are.
            Assert.Contains(tab.RecordedOutputLinesForTests, line => line.EndsWith("SCPI >> :ACQuire:MDEPth?", StringComparison.Ordinal));
            Assert.True(rigol.Running);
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

            DeepTestStepRow first = tab.DeepTestRowsForTests[0];
            Assert.True(first.IsFailed);
            Assert.Contains("No way of reading its trace is chosen.", first.Detail);
            Assert.All(tab.DeepTestRowsForTests.Skip(1), row => Assert.False(row.IsPassed || row.IsFailed));
            Assert.Equal("Siglent SDS1000X-E did not pass every step", tab.DeepTestHeadingText.Text);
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

            Assert.True(tab.DeepTestActionsPanel.IsVisible);
            Assert.True(tab.MakeOwnCopyButton.IsVisible);
            Assert.False(tab.EditMyModelFromTestButton.IsVisible);
            Assert.Equal(TabOscilloscope.NoValuesOnShippedModel, tab.DeepTestIntroText.Text);

            Click(tab.MakeOwnCopyButton);
            await tab.OwnCopyRunForTests;
            Dispatcher.UIThread.RunJobs();

            // The copy made and opened - its values the shipped one's, none of a deep capture until they are typed.
            MainDocument.OscilloscopeRow mine = Assert.Single(DataTreeJson.ReadMain(File.ReadAllText(this.OwnModelsFile)).Oscilloscopes);
            Assert.Equal("DS1000Z (my version)", mine.SeriesOrModel);
            Assert.Null(mine.WaveformReading);
            Assert.Equal(("Rigol", "DS1000Z (my version)"), tab.EditedModelForTests);
            Assert.Equal("An update of the published Rigol DS1000Z", tab.SubmitModelAsComboBox.SelectedItem);
            Assert.False(tab.DeepTestActionsPanel.IsVisible);
            Assert.True(tab.IsSessionEstablishedForTests);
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
            Assert.Equal(TabOscilloscope.NoValuesOnOwnModel, tab.DeepTestIntroText.Text);

            Click(tab.EditMyModelFromTestButton);
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(("Rigol", "DS1054Z"), tab.EditedModelForTests);
            Assert.Contains(tab.ModelFieldsPanel.GetLogicalDescendants().OfType<TextBlock>(), block => block.Text == TabOscilloscope.DeepCaptureIntro);
        });
    }

    // A model of the user's own keeps the read speed measured, at a press - and the button goes.
    [Fact]
    public async Task A_model_of_the_user_s_own_keeps_the_read_speed_measured()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope made = TabConnectedTo(new SimulatedRigol(), "Rigol", "DS2000A");
            Click(made.ScopeNotListedButton);
            made.NewModelNameTextBox.Text = "DS2202A";
            await made.CreateModelAsync();
            made.UseConnectedClientForTests(new SimulatedRigol());

            await TestAsync(made);

            Assert.True(made.UseMeasuredReadSpeedButton.IsVisible);
            string offered = ((string)made.UseMeasuredReadSpeedButton.Content!)["Use ".Length..^" as its read speed".Length];
            Assert.True(ScopeModelNumbers.TryParseBytesPerSecond(offered, out _), offered);

            Click(made.UseMeasuredReadSpeedButton);
            await made.LastModelSaveForTests;

            Assert.False(made.UseMeasuredReadSpeedButton.IsVisible);
            MainDocument.OscilloscopeRow mine = Assert.Single(DataTreeJson.ReadMain(File.ReadAllText(this.OwnModelsFile)).Oscilloscopes);
            Assert.Equal("DS2202A", mine.SeriesOrModel);
            Assert.Equal(offered, mine.ReadSpeed);
        });
    }
}
