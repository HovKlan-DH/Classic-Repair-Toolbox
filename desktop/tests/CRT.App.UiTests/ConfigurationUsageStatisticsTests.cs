using Avalonia.Controls;
using Avalonia.Controls.Documents;
using CRT;
using Handlers.DataHandling;
using Handlers.OnlineHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "SEND USAGE STATISTICS" ON THE "Configuration" TAB (owner request, 2026-12-12: "make this data collection as an opt-out in the
// application, like I need to do for the iPhone app ... Can you make an opt-out in the "Configuration" tab, at the bottom, but before
// the buttons with folders?"): a section of its own after the "Maintainer" settings and before "Introduction tours" and the files'
// buttons - never between those two, which the tab's tour frames as one box - checked from the saved setting, and unchecked it writes
// the setting and throws away the board views still waiting - nothing recorded before is sent after.
//
// Its "Learn more" ends in the web browser, so it is not clicked (rule 6); WikiHelpPageNamesTests holds its page to the Wiki.
// UserSettings and BoardViewReporter are statics this "HeadlessUi" class cannot isolate by collection, so each test points both at
// files of its own and leaves them pointing at empty ones.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class ConfigurationUsageStatisticsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public ConfigurationUsageStatisticsTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        BoardViewReporter.LoadFrom(this.thisWorkspace.Path_(BoardViewReporter.FileName));
    }

    // An EMPTY settings file, never a missing one: LoadFrom keeps the settings in memory when there is no file.
    public void Dispose()
    {
        BoardViewReporter.LoadFrom(string.Empty);
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        this.thisWorkspace.Dispose();
    }

    [Fact]
    public void Its_section_stands_after_the_Maintainer_settings_and_before_the_tours_and_the_files()
    {
        UiTest.Run(() =>
        {
            var tab = new TabConfiguration();
            CheckBox send = tab.GetControl<CheckBox>("SendUsageStatisticsCheckBox");
            Grid row = Assert.IsType<Grid>(send.Parent);
            StackPanel settings = Assert.IsType<StackPanel>(row.Parent);

            int at = settings.Children.IndexOf(row);
            int maintainer = settings.Children.IndexOf(tab.GetControl<CheckBox>("ShowMaintainerTabOnlyWhenWorkWaitingCheckBox"));
            int tours = settings.Children.IndexOf(tab.GetControl<Button>("TakeToursAgainButton"));
            int problems = settings.Children.IndexOf(tab.GetControl<Button>("ShowProblemsButton"));

            Assert.Equal("Send anonymous usage statistics", send.Content);
            Assert.True(
                maintainer < at && at < tours && tours < problems,
                $"The check box stands at {at}, the last of the Maintainer settings at {maintainer}, the tours' button at {tours} and the first of the files' buttons at {problems}");

            // Its own heading, right above it.
            Assert.Contains(
                settings.Children.Skip(maintainer + 1).Take(at - maintainer - 1).OfType<Border>(),
                heading => heading.Classes.Contains("SectionHeading") && heading.Child is TextBlock { Text: "Usage statistics" });

            Assert.Equal(row, tab.GetControl<Button>("SendUsageStatisticsHelpButton").Parent);
        });
    }

    // ###########################################################################################
    // Under the check box what the data is for, the "Fun facts" page linked in it (owner request, 2026-12-13) - its words as
    // TabConfiguration.UsageStatisticsTextParts says them, "Fun facts" alone the link and opening that page.
    // ###########################################################################################
    [Fact]
    public void Its_text_says_what_the_data_is_for_and_links_the_Fun_facts_page()
    {
        UiTest.Run(() =>
        {
            var tab = new TabConfiguration();
            var window = new Window { Content = tab, Width = 900, Height = 700 };
            window.Show();

            try
            {
                TextBlock text = tab.GetControl<TextBlock>("SendUsageStatisticsText");
                text.BringIntoView();
                Avalonia.Threading.Dispatcher.UIThread.RunJobs();

                Assert.Null(text.Text);
                Assert.Equal(
                    string.Concat(TabConfiguration.UsageStatisticsTextParts.Select(part => part.Text)),
                    string.Concat(text.Inlines!.OfType<Run>().Select(run => run.Text)));
                Assert.StartsWith("The data is anonymous", text.Inlines!.OfType<Run>().First().Text, StringComparison.Ordinal);
                Assert.Equal("Fun facts", Assert.Single(text.Inlines!.OfType<Run>(), run => run.TextDecorations != null).Text);

                int link = TabConfiguration.UsageStatisticsTextParts[0].Text.Length;
                // A click there would open the page - clicked, it opens the web browser (rule 6).
                Assert.Equal(AppConfig.FunFactsPageUrl, LinkClicks.UrlAt(text, text.TextLayout!.HitTestTextPosition(link + 1).Center));
                Assert.Null(LinkClicks.UrlAt(text, text.TextLayout!.HitTestTextPosition(1).Center));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // ###########################################################################################
    // An alpha's or a beta's usage statistics go to the test server (owner decision, 2026-12-14), so under the text naming the
    // Fun facts page a line says they are not counted there - in a pre-release only: a release's ARE what the page counts.
    // ###########################################################################################
    [Fact]
    public void A_pre_release_says_its_statistics_go_to_the_test_server()
    {
        UiTest.Run(() =>
        {
            var tab = new TabConfiguration();
            TextBlock note = tab.GetControl<TextBlock>("SendUsageStatisticsTestServerNote");

            Assert.Equal(AppConfig.UsesTestServer, note.IsVisible);
            Assert.Equal(Handlers.Online.ContributionServer.UsageStatisticsNote, note.Text);
            Assert.Contains("test server", note.Text, StringComparison.Ordinal);
            Assert.Contains("Fun facts", note.Text, StringComparison.Ordinal);

            // Right under the text it qualifies.
            StackPanel settings = Assert.IsType<StackPanel>(note.Parent);
            Assert.Equal(settings.Children.IndexOf(tab.GetControl<TextBlock>("SendUsageStatisticsText")) + 1, settings.Children.IndexOf(note));
        });
    }

    // Checked as saved - checked with nothing saved, unchecked once unchecked.
    [Fact]
    public void The_check_box_starts_as_the_saved_setting_says()
    {
        foreach (bool saved in new[] { true, false })
        {
            UserSettings.SendUsageStatistics = saved;

            UiTest.Run(() =>
            {
                var tab = new TabConfiguration();

                Assert.Equal(saved, tab.GetControl<CheckBox>("SendUsageStatisticsCheckBox").IsChecked);
            });
        }
    }

    [Fact]
    public void Unchecked_it_writes_the_setting_and_throws_the_waiting_board_views_away()
    {
        BoardViewReporter.Record("Commodore/C64/250407", false, DateTimeOffset.UtcNow);
        Assert.True(BoardViewReporter.HasWaiting);

        UiTest.Run(() =>
        {
            var tab = new TabConfiguration();
            CheckBox send = tab.GetControl<CheckBox>("SendUsageStatisticsCheckBox");

            send.IsChecked = false;
            Assert.False(UserSettings.SendUsageStatistics);
            Assert.False(BoardViewReporter.HasWaiting);

            // Checked again: views are counted again from now on.
            send.IsChecked = true;
            Assert.True(UserSettings.SendUsageStatistics);
        });

        BoardViewReporter.Record("Commodore/C64/250407", false, DateTimeOffset.UtcNow);
        Assert.True(BoardViewReporter.HasWaiting);
    }

    // ###########################################################################################
    // Unchecked in another copy of CRT on this computer, and taken here by the daily look (code review loop, 2026-12-12, round 5):
    // the box - read once as the tab was made - showed it checked. It shows the setting each time the tab is shown, and showing it
    // changes nothing: no setting is written, so no marker file appears beside the settings.
    // ###########################################################################################
    [Fact]
    public void Shown_again_the_check_box_says_what_another_copy_of_CRT_unchecked()
    {
        UiTest.Run(() =>
        {
            var tab = new TabConfiguration();
            CheckBox send = tab.GetControl<CheckBox>("SendUsageStatisticsCheckBox");
            Assert.True(send.IsChecked);

            Assert.True(UserSettings.TakeUsageStatisticsUnchecked());

            var window = new Window { Content = tab, Width = 900, Height = 700 };
            window.Show();

            try
            {
                Assert.False(send.IsChecked);
                Assert.False(UserSettings.SendUsageStatistics);
                Assert.False(File.Exists(UserSettings.UsageStatisticsOffMarkerPath));
            }
            finally
            {
                window.Close();
            }
        });
    }
}
