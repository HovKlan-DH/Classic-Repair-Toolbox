using Avalonia.Controls;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The "Oscilloscope" tab's right side as ONE strip of screens (owner requests, 2026-12-05): "Edit my model" a tab of its own while
// the editor is open, "Test results" showing "Run full test suite" step by step as "Test deep capture" is shown - each command's box
// framed in the editor as its step went - "Clear log" over the communication log, and the editor's "Let an AI assistant help".
// Driven through the tab's controls, the scope a scripted one answering as a scope would.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class TabOscilloscopeTestResultsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public TabOscilloscopeTestResultsTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings.json", "{}"));

        string main = MainFiles.Write(
            this.thisWorkspace.Root,
            [new MainFiles.Board("Commodore/C64/250407", "C64", "250407")],
            [FullModel("Rigol", "DS1000Z")]);

        DataManager.LoadFrom(this.thisWorkspace.Root, main, this.thisWorkspace.Path_("own-oscilloscopes.json"));
    }

    public void Dispose()
    {
        DataManager.LoadFrom(this.thisWorkspace.Root, "does-not-exist.json");
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings-after.json", "{}"));
        this.thisWorkspace.Dispose();
    }

    // Every command of the model's "Oscilloscope" part a scope must have - what the trigger types read and set left out, so the suite
    // passes them over.
    private static MainDocument.OscilloscopeRow FullModel(string brand, string series)
    {
        var model = new MainDocument.OscilloscopeRow
        {
            Brand = brand,
            SeriesOrModel = series,
            Port = "5555",
            TimeDivList = "1ms,2ms",
            VoltsDivList = "1V,2V",
        };

        foreach ((ScopeCommand command, string text) in new (ScopeCommand, string)[]
        {
            (ScopeCommand.Identify, "*IDN?"),
            (ScopeCommand.DrainErrorQueue, ":SYST:ERR?"),
            (ScopeCommand.OperationComplete, "*OPC?"),
            (ScopeCommand.ClearStatistics, ":MEAS:STAT:RES"),
            (ScopeCommand.QueryActiveTrigger, ":TRIG:STAT?"),
            (ScopeCommand.Stop, ":STOP"),
            (ScopeCommand.Single, ":SING"),
            (ScopeCommand.Run, ":RUN"),
            (ScopeCommand.QueryTriggerMode, ":TRIG:MODE?"),
            (ScopeCommand.QueryTriggerLevel, ":TRIG:EDGE:LEV?"),
            (ScopeCommand.SetTriggerLevel, ":TRIG:EDGE:LEV {0}"),
            (ScopeCommand.QueryTimeDiv, ":TIM:SCAL?"),
            (ScopeCommand.SetTimeDiv, ":TIM:SCAL {0}"),
            (ScopeCommand.QueryVoltsDiv, ":CHAN1:SCAL?"),
            (ScopeCommand.SetVoltsDiv, ":CHAN1:SCAL {0}"),
            (ScopeCommand.DumpImage, ":DISP:DATA?"),
        })
        {
            ScopeModelFields.Of(command).Set(model, text);
        }

        return model;
    }

    private static void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

    // The tab on the user's own copy of the published model, `scope` its session - the editor open on it.
    private static async Task<TabOscilloscope> OwnModelConnectedToAsync(IScopeClient scope, Action<MainDocument.OscilloscopeRow>? change = null)
    {
        MainDocument.OscilloscopeRow own = FullModel("Rigol", "DS1054Z");
        change?.Invoke(own);
        Assert.Null(await DataManager.SaveOwnScopeModelsAsync([own]));

        var tab = new TabOscilloscope();
        tab.VendorComboBox.SelectedItem = "Rigol";
        tab.SeriesOrModelComboBox.SelectedItem = "DS1054Z";
        tab.HostTextBox.Text = "192.0.2.10";
        tab.PortTextBox.Text = "5555";
        Dispatcher.UIThread.RunJobs();
        tab.UseConnectedClientForTests(scope);
        tab.ShowModelToEdit("Rigol", "DS1054Z");
        return tab;
    }

    private static async Task RunSuiteAsync(TabOscilloscope tab)
    {
        Click(tab.RunFullTestSuiteButton);
        await tab.SuiteRunForTests;
        Dispatcher.UIThread.RunJobs();
    }

    private static string Label(ScopeCommand command) => ScopeModelFields.Of(command).Label;

    // ###########################################################################################
    // "EDIT MY MODEL" IS A TAB OF THE STRIP (owner request, 2026-12-05: "I want this as its own seperate tab"): there only while the
    // editor is open, named as what it shows, shown as it opens; the other screens still a click away, the editor kept open behind
    // them; its "Close" takes the tab away and shows the log.
    // ###########################################################################################
    [Fact]
    public void Edit_my_model_is_a_tab_of_the_strip_while_the_editor_is_open()
    {
        UiTest.Run(() =>
        {
            var tab = new TabOscilloscope();
            tab.VendorComboBox.SelectedItem = "Rigol";
            tab.SeriesOrModelComboBox.SelectedItem = "DS1000Z";

            Assert.False(tab.ModelEditorTabButton.IsVisible);
            Assert.Equal(OscilloscopeScreen.CommunicationLog, tab.ScreenShown);

            Click(tab.ScopeNotListedButton);
            Assert.True(tab.ModelEditorTabButton.IsVisible);
            Assert.Equal("My scope is not listed", tab.ModelEditorTabLabel.Text);
            Assert.Equal(OscilloscopeScreen.ModelEditor, tab.ScreenShown);
            Assert.Contains("Selected", tab.ModelEditorTabButton.Classes);
            Assert.False(tab.CommunicationLogPanel.IsVisible);

            // Another screen shown, the editor stays open behind it.
            Click(tab.TestResultsTabButton);
            Assert.Equal(OscilloscopeScreen.TestResults, tab.ScreenShown);
            Assert.True(tab.IsModelEditorOpen);
            Click(tab.ModelEditorTabButton);
            Assert.Equal(OscilloscopeScreen.ModelEditor, tab.ScreenShown);

            Click(tab.ModelEditorCloseButton);
            Assert.False(tab.ModelEditorTabButton.IsVisible);
            Assert.False(tab.IsModelEditorOpen);
            Assert.Equal(OscilloscopeScreen.CommunicationLog, tab.ScreenShown);

            // With the editor closed, its screen cannot be asked for.
            tab.ShowOutputTab(OscilloscopeScreen.ModelEditor);
            Assert.Equal(OscilloscopeScreen.CommunicationLog, tab.ScreenShown);
        });
    }

    [Fact]
    public async Task An_own_model_s_editor_tab_reads_Edit_my_model()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope());

            Assert.Equal("Edit my model", tab.ModelEditorTabLabel.Text);
            Assert.Equal(OscilloscopeScreen.ModelEditor, tab.ScreenShown);

            // Closed behind another screen, that screen stays.
            Click(tab.CollectionsTabButton);
            tab.CloseModelEditor();
            Assert.Equal(OscilloscopeScreen.Collections, tab.ScreenShown);
            Assert.False(tab.ModelEditorTabButton.IsVisible);
        });
    }

    // ###########################################################################################
    // "CLEAR LOG" (owner request, 2026-12-05: "I want it possible to clear the log, so I can see all context for a specific test I
    // will run"): what is shown and what waits to be shown, both gone.
    // ###########################################################################################
    [Fact]
    public async Task Clear_log_empties_the_log_and_what_waits_to_be_shown()
    {
        await UiTest.RunAsync(async () =>
        {
            var tab = new TabOscilloscope();
            OscilloscopeEntry model = DataManager.Oscilloscopes.Single();

            await tab.ExecutePaletteForTestsAsync(new AnsweringScope(), model, ScopeCommandPalette.Identify);
            await WaitForLogAsync(tab, log => log.Contains("*IDN?", StringComparison.Ordinal));

            await tab.ExecutePaletteForTestsAsync(new AnsweringScope(), model, ScopeCommandPalette.Identify);
            Click(tab.ClearLogButton);
            Assert.Empty(tab.LogShownForTests);

            // What was waiting to be shown as it was pressed is not shown afterwards.
            await Task.Delay(150);
            Dispatcher.UIThread.RunJobs();
            Assert.Empty(tab.LogShownForTests);

            // What comes after it is.
            await tab.ExecutePaletteForTestsAsync(new AnsweringScope(), model, ScopeCommandPalette.Identify);
            await WaitForLogAsync(tab, log => log.Contains("*IDN?", StringComparison.Ordinal));
        });
    }

    private static async Task WaitForLogAsync(TabOscilloscope tab, Func<string, bool> holds)
    {
        for (int attempt = 0; attempt < 200 && !holds(tab.LogShownForTests); attempt++)
        {
            await Task.Delay(10);
            Dispatcher.UIThread.RunJobs();
        }

        Assert.True(holds(tab.LogShownForTests), "The log never showed it: " + tab.LogShownForTests);
    }

    // ###########################################################################################
    // "RUN FULL TEST SUITE" STEP BY STEP ON "Test results" (owner request, 2026-12-05: "I want this UI where I can see each step pass
    // or fail"): a step per command of the "Oscilloscope" part, in the suite's order, what it sent or got back - one the model has no
    // command for passed over and said why - and each command's box framed green in the editor.
    // ###########################################################################################
    [Fact]
    public async Task Run_full_test_suite_shows_each_step_and_frames_the_boxes()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope());

            await RunSuiteAsync(tab);

            Assert.Equal(OscilloscopeScreen.TestResults, tab.ScreenShown);
            Assert.Equal("Rigol DS1054Z passed the full test suite", tab.TestResultsHeadingForTests);
            Assert.Equal("Every step passed.", tab.TestResultsIntroForTests);
            Assert.True(tab.CopyTestResultsButton.IsVisible);
            Assert.False(tab.TestResultsActionsPanel.IsVisible);

            Assert.Equal(
                ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder().Select(palette => Label(ScopeCommandPaletteDefinitions.GetCommands(palette)[0])),
                tab.TestRowsForTests.Select(row => row.Name));

            TestStepRow identify = tab.TestRowsForTests.First(row => row.Name == Label(ScopeCommand.Identify));
            Assert.True(identify.IsPassed);
            Assert.StartsWith("Answered RIGOL TECHNOLOGIES,DS1054Z", identify.Detail, StringComparison.Ordinal);
            Assert.Equal("Sent :TIM:SCAL 0.001", tab.TestRowsForTests.First(row => row.Name == Label(ScopeCommand.SetTimeDiv)).Detail);

            TestStepRow edge = tab.TestRowsForTests.First(row => row.Name == Label(ScopeCommand.QueryTriggerEdge));
            Assert.False(edge.IsPassed || edge.IsFailed);
            Assert.StartsWith("Passed over - ", edge.Detail, StringComparison.Ordinal);

            Assert.True(tab.TrialMarkForTests(ScopeCommand.Identify));
            Assert.True(tab.TrialMarkForTests(ScopeCommand.SetTimeDiv));
            Assert.Null(tab.TrialMarkForTests(ScopeCommand.QueryTriggerEdge));
        });
    }

    // A picture sent with no block round it - every Siglent's (second opinion on the commands, 2026-12-23) - is a picture as any other,
    // its size said.
    [Fact]
    public async Task A_screen_picture_with_no_block_round_it_is_said_with_its_size()
    {
        await UiTest.RunAsync(async () =>
        {
            var bmp = new byte[54 + (480 * 2400)];
            bmp[0] = (byte)'B';
            bmp[1] = (byte)'M';
            BitConverter.GetBytes(800).CopyTo(bmp, 18);
            BitConverter.GetBytes(480).CopyTo(bmp, 22);
            BitConverter.GetBytes((short)24).CopyTo(bmp, 28);
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope { Picture = bmp });

            await RunSuiteAsync(tab);

            TestStepRow picture = tab.TestRowsForTests.First(row => row.Name == Label(ScopeCommand.DumpImage));
            Assert.True(picture.IsPassed);
            Assert.StartsWith("A 800 x 480 picture of the screen", picture.Detail, StringComparison.Ordinal);
        });
    }

    // A command the scope's "Last error" refused fails its step - said with the error, its box red - and the suite goes on.
    [Fact]
    public async Task A_command_the_scope_refused_fails_its_step_and_the_suite_goes_on()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope { RefusedAfter = ":STOP" });

            await RunSuiteAsync(tab);

            TestStepRow stop = tab.TestRowsForTests.First(row => row.Name == Label(ScopeCommand.Stop));
            Assert.True(stop.IsFailed);
            Assert.Equal("Sent :STOP - the scope's \"Last error\" said -113,\"Undefined header\"", stop.Detail);
            Assert.True(tab.TestRowsForTests.Last().IsPassed);

            Assert.Equal("Rigol DS1054Z did not pass every step", tab.TestResultsHeadingForTests);
            Assert.Equal(TabOscilloscope.FailedOnOwnModel, tab.TestResultsIntroForTests);
            Assert.True(tab.EditMyModelFromTestButton.IsVisible);
            Assert.False(tab.TrialMarkForTests(ScopeCommand.Stop));
        });
    }

    // A step that cannot be done stops the suite: it fails with why, every step after it is not tried, its box is red - and a
    // shipped model offers its own copy, the boxes framed in it as the test left them.
    [Fact]
    public async Task A_step_that_cannot_be_done_stops_the_suite_and_the_rest_is_not_tried()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope(), own => own.ClearStatistics = string.Empty);

            await RunSuiteAsync(tab);

            List<TestStepRow> rows = tab.TestRowsForTests.ToList();
            int stopped = rows.FindIndex(row => row.IsFailed);
            Assert.Equal(Label(ScopeCommand.ClearStatistics), rows[stopped].Name);
            Assert.Contains("No SCPI command text is defined for ClearStatistics", rows[stopped].Detail, StringComparison.Ordinal);
            Assert.All(rows.Take(stopped), row => Assert.True(row.IsPassed, row.Name));
            Assert.All(rows.Skip(stopped + 1), row => Assert.Equal(TabOscilloscope.NotTried, row.Detail));
            Assert.Equal(ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder().Count, rows.Count);
            Assert.False(tab.TrialMarkForTests(ScopeCommand.ClearStatistics));
        });
    }

    // "Copy results" copies the suite's steps as "Test deep capture"'s are - for the "Feedback" tab.
    [Fact]
    public async Task Copy_results_copies_the_suite_s_steps()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope());
            var window = new Window { Content = tab, Width = 1200, Height = 900 };
            window.Show();

            await RunSuiteAsync(tab);
            Click(tab.CopyTestResultsButton);
            Dispatcher.UIThread.RunJobs();

            string copied = (await window.Clipboard!.TryGetTextAsync())!;
            Assert.StartsWith("\"Run full test suite\" on Rigol DS1054Z, ", copied, StringComparison.Ordinal);
            Assert.EndsWith(": passed", copied.Split(Environment.NewLine)[0], StringComparison.Ordinal);
            Assert.Contains($"- {Label(ScopeCommand.Identify)}: passed - Answered RIGOL", copied, StringComparison.Ordinal);
            window.Close();
        });
    }

    // ###########################################################################################
    // "LET AN AI ASSISTANT HELP" (owner request, 2026-12-05): over the editor, the Wiki page's address shown to give an AI, and the
    // request copied holds the model edited and its values - on the new-model form, the model it starts from.
    // ###########################################################################################
    [Fact]
    public async Task The_editor_offers_an_AI_the_page_and_a_request_with_the_model_s_values()
    {
        await UiTest.RunAsync(async () =>
        {
            TabOscilloscope tab = await OwnModelConnectedToAsync(new AnsweringScope());

            Assert.True(tab.AiHelpPanel.IsVisible);
            Assert.Equal(AppConfig.WikiPageUrl(AppConfig.WikiPageOscilloscopeModel), tab.AiHelpPageText.Text);
            Assert.Equal(TabOscilloscope.AiHelpIntro, tab.AiHelpText.Text);

            string request = tab.AiRequest()!;
            Assert.Contains("My oscilloscope: Rigol DS1054Z.", request, StringComparison.Ordinal);
            Assert.Contains($"- {Label(ScopeCommand.Identify)}: *IDN?", request, StringComparison.Ordinal);
            Assert.Contains(AppConfig.WikiPagePlainUrl(AppConfig.WikiPageOscilloscopeModel), request, StringComparison.Ordinal);

            Click(tab.ScopeNotListedButton);
            tab.NewModelNameTextBox.Text = "MSO5074";
            string starting = tab.AiRequest()!;
            Assert.Contains("My oscilloscope: Rigol MSO5074.", starting, StringComparison.Ordinal);
            Assert.Contains("to start from, Rigol ", starting, StringComparison.Ordinal);
        });
    }

    // ###########################################################################################
    // A scope answering every reading of the model: its identity, no error, done, triggered, edge mode, and 1 ms or 1 V for the rest -
    // and a picture of its screen. `RefusedAfter` the command after which "Last error" says one.
    // ###########################################################################################
    private sealed class AnsweringScope : IScopeClient
    {
        private bool thisRefusing;

        public string? RefusedAfter { get; init; }

        public byte[] Picture { get; init; } = [.. "#9000000004"u8, 1, 2, 3, 4];

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.thisRefusing = string.Equals(commandText, this.RefusedAfter, StringComparison.Ordinal);
            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) => Task.FromResult(commandText switch
        {
            "*IDN?" => "RIGOL TECHNOLOGIES,DS1054Z,DS1ZA000000001,00.04.04",
            ":SYST:ERR?" => this.thisRefusing ? "-113,\"Undefined header\"" : "0,\"No error\"",
            "*OPC?" => "1",
            ":TRIG:STAT?" => "TD",
            ":TRIG:MODE?" => "EDGE",
            ":TIM:SCAL?" => "1.000000e-03",
            _ => "1.000000e+00",
        });

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            Task.FromResult(this.Picture);
    }
}
