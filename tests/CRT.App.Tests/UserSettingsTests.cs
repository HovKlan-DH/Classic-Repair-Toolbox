using System.Text.Json;
using System.Text.Json.Nodes;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// Characterisation tests for UserSettings - the JSON preferences file in the user's AppData.
//
// UserSettings is a static singleton whose setters save to disk immediately, which is exactly
// why it was untestable before: touching it from a test would rewrite the developer's real
// settings. Load() now resolves the AppData path and delegates to the internal LoadFrom(path),
// so these tests point it at a temporary file instead. NOTHING here calls Load().
//
// The class is global mutable state, so this whole file is one xUnit collection: the tests run
// sequentially and each one re-loads a fresh settings file first.
[Collection("UserSettings")]
public sealed class UserSettingsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    // The check-in kept as a release keeps it, whatever this build's version is (2026-12-14): an alpha or a beta keeps it under
    // names of its own, and the tests below read the settings file's names.
    public UserSettingsTests() => UserSettings.CheckInsGoToTestServerForTests = false;

    public void Dispose()
    {
        // Detach from the temp file so nothing written later can reach a real settings file.
        this.LoadSettings("{}");
        this.thisWorkspace.Dispose();
        UserSettings.CheckInsGoToTestServerForTests = null;
    }

    /// <summary>Writes a settings file with the given JSON and loads it - and what loading saves, written.</summary>
    private string LoadSettings(string json)
    {
        string path = this.thisWorkspace.Path_(Guid.NewGuid().ToString("N") + ".json");
        File.WriteAllText(path, json);
        UserSettings.LoadFrom(path);
        UserSettings.Flush();
        return path;
    }

    // The file as saved - what waits to be written written first (UserSettings.Flush, 2026-11-16).
    private static JsonNode ReadJson(string path) =>
        JsonNode.Parse(ReadSaved(path))!;

    private static string ReadSaved(string path)
    {
        UserSettings.Flush();
        return File.ReadAllText(path);
    }

    // Whether a catalogue key is ticked / collapsed, by the rule the app itself reads the
    // settings with (CatalogueVisibility over the snapshots) - UserSettings has no key-by-key
    // getters since nothing in CRT asked one (code review, 2026-10-13).
    private static bool IsCatalogueKeyChecked(string key) =>
        !CatalogueVisibility.IsKeyListed(UserSettings.CatalogueUncheckedKeysSnapshot, key);

    private static bool IsCatalogueKeyCollapsed(string key) =>
        CatalogueVisibility.IsKeyListed(UserSettings.CatalogueCollapsedKeysSnapshot, key);

    // ---------------------------------------------------------------------- defaults

    // ###########################################################################################
    // "SEND USAGE STATISTICS" IS AN OPT-OUT (owner request, 2026-12-12: "make this data collection as an opt-out in the application"):
    // checked in a file from before it, and with nothing said; unchecked it is written as "sendUsageStatistics": false and read back.
    // ###########################################################################################
    [Fact]
    public void Usage_statistics_are_sent_until_unchecked_and_the_choice_is_kept()
    {
        string path = this.LoadSettings("{}");
        Assert.True(UserSettings.SendUsageStatistics);
        Assert.Null(ReadJson(path)["sendUsageStatistics"]);

        UserSettings.SendUsageStatistics = false;
        Assert.False(ReadJson(path)["sendUsageStatistics"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.SendUsageStatistics);

        this.LoadSettings("""{ "sendUsageStatistics": true }""");
        Assert.True(UserSettings.SendUsageStatistics);
    }

    // ###########################################################################################
    // AN OLDER CRT'S SAVE NEVER CHECKS IT AGAIN (code review, 2026-12-12). CRT 3.x and 4.0 read and write the same settings file and
    // keep only the settings they know, so their save drops "sendUsageStatistics" - which read as checked, and CRT 4.1 sent again
    // without a word. Unchecked is also kept in "<settings>.no-usage-statistics", which no older CRT touches; checked again takes
    // it away, and a value in the settings file wins over it.
    // ###########################################################################################
    [Fact]
    public void Unchecked_survives_an_older_CRT_saving_the_settings_without_it()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SendUsageStatistics = false;
        string marker = UserSettings.UsageStatisticsOffMarkerPath!;
        Assert.Equal(Path.GetDirectoryName(path), Path.GetDirectoryName(marker));
        Assert.True(File.Exists(marker));

        // CRT 4.0 saves the settings as it knows them: the value is gone.
        UserSettings.Flush();
        File.WriteAllText(path, "{}");
        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.SendUsageStatistics);

        // Checked again: the file goes, and a missing value reads as checked once more.
        UserSettings.SendUsageStatistics = true;
        Assert.False(File.Exists(marker));
        UserSettings.Flush();
        File.WriteAllText(path, "{}");
        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.SendUsageStatistics);

        // The settings file's own value wins over the marker.
        File.WriteAllText(marker, string.Empty);
        File.WriteAllText(path, """{ "sendUsageStatistics": true }""");
        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.SendUsageStatistics);
    }

    // ###########################################################################################
    // THE CHECK-IN'S DAY NUMBER (owner request, 2026-12-12) is the same all day until the service answers, and a new one the next
    // day - and it is let go of once the service answered or usage statistics are unchecked (code review, 2026-12-12): nothing more
    // is sent with it, and the settings file can be sent with feedback.
    // ###########################################################################################
    [Fact]
    public async Task The_check_in_day_number_is_kept_for_its_day_until_answered_or_unchecked()
    {
        string path = this.LoadSettings("{}");

        string? number = await UserSettings.CheckInDayNumberForAsync("2026-12-12");
        Assert.True(CheckInContract.IsDayNumber(number));
        Assert.Equal(number, await UserSettings.CheckInDayNumberForAsync("2026-12-12"));
        Assert.Equal(number, ReadJson(path)["checkInDayNumber"]!.GetValue<string>());
        Assert.NotEqual(number, await UserSettings.CheckInDayNumberForAsync("2026-12-13"));

        UserSettings.SendUsageStatistics = false;
        Assert.Null(ReadJson(path)["checkInDayNumber"]);
        Assert.Null(ReadJson(path)["checkInDayNumberDay"]);

        UserSettings.SendUsageStatistics = true;
        await UserSettings.CheckInDayNumberForAsync("2026-12-13");
        UserSettings.NoteCheckedIn("2026-12-13");
        Assert.Equal("2026-12-13", UserSettings.LastCheckInDay);
        Assert.Null(ReadJson(path)["checkInDayNumber"]);
        Assert.Null(ReadJson(path)["checkInDayNumberDay"]);
    }

    // ###########################################################################################
    // An alpha or a beta checks in to the test instance (owner decision, 2026-12-14) and keeps its day number under names of its own,
    // the release's left as they are - and unchecked, nothing goes to either service, so neither's number is kept.
    // ###########################################################################################
    [Fact]
    public async Task Each_services_day_number_is_its_own_and_unchecking_lets_go_of_both()
    {
        string path = this.LoadSettings("{}");

        string? release = await UserSettings.CheckInDayNumberForAsync("2026-12-12");
        UserSettings.CheckInsGoToTestServerForTests = true;
        string? preRelease = await UserSettings.CheckInDayNumberForAsync("2026-12-12");

        Assert.NotEqual(release, preRelease);
        Assert.Equal(release, ReadJson(path)["checkInDayNumber"]!.GetValue<string>());
        Assert.Equal(preRelease, ReadJson(path)["checkInDayNumberTest"]!.GetValue<string>());
        Assert.Equal("2026-12-12", ReadJson(path)["checkInDayNumberDayTest"]!.GetValue<string>());

        UserSettings.SendUsageStatistics = false;

        foreach (string name in new[] { "checkInDayNumber", "checkInDayNumberDay", "checkInDayNumberTest", "checkInDayNumberDayTest" })
            Assert.Null(ReadJson(path)[name]);
    }

    // ###########################################################################################
    // A RELEASE AND AN ALPHA OR A BETA OPEN AT ONCE (code review, 2026-12-14): each writes the whole settings file, and neither ever
    // changes the other's check-in - so a save writes the other service's check-in as the FILE holds it, never as this copy read
    // it at launch. Written back stale, the other copy started again that day found no check-in and was counted a second time.
    // ###########################################################################################
    [Theory]
    [InlineData(false, "lastCheckInDayTest", "checkInDayNumberTest", "checkInDayNumberDayTest")]
    [InlineData(true, "lastCheckInDay", "checkInDayNumber", "checkInDayNumberDay")]
    public void A_save_keeps_the_other_services_check_in_another_copy_of_CRT_did_meanwhile(
        bool testServer, string otherDay, string otherNumber, string otherNumberDay)
    {
        UserSettings.CheckInsGoToTestServerForTests = testServer;
        string path = this.LoadSettings("{}");
        string number = Handlers.DataHandling.CheckInContract.NewDayNumber();

        // The other copy checks in after this one read the file.
        JsonObject file = ReadJson(path).AsObject();
        file[otherDay] = "2026-12-14";
        file[otherNumber] = number;
        file[otherNumberDay] = "2026-12-14";
        File.WriteAllText(path, file.ToJsonString());

        UserSettings.Region = "NTSC";

        JsonNode saved = ReadJson(path);
        Assert.Equal("NTSC", (string?)saved["region"]);
        Assert.Equal("2026-12-14", (string?)saved[otherDay]);
        Assert.Equal(number, (string?)saved[otherNumber]);
        Assert.Equal("2026-12-14", (string?)saved[otherNumberDay]);
    }

    // This copy's own check-in is its own, whatever the file says; and unchecked here, the other service's day number stays let
    // go of (ForgetEveryDayNumber) - only its day is the file's.
    [Fact]
    public void The_other_services_check_in_is_taken_from_the_file_but_its_day_number_not_while_unchecked_here()
    {
        string onDisk = """{"lastCheckInDay":"2026-12-10","lastCheckInDayTest":"2026-12-14","checkInDayNumberTest":"n","checkInDayNumberDayTest":"2026-12-14"}""";

        JsonNode sending = JsonNode.Parse(UserSettings.WithOtherServicesCheckIn("""{"lastCheckInDay":"2026-12-13"}""", onDisk, checkInsGoToTestServer: false))!;
        Assert.Equal("2026-12-13", (string?)sending["lastCheckInDay"]);
        Assert.Equal("2026-12-14", (string?)sending["lastCheckInDayTest"]);
        Assert.Equal("n", (string?)sending["checkInDayNumberTest"]);

        JsonNode unchecked_ = JsonNode.Parse(UserSettings.WithOtherServicesCheckIn("""{"sendUsageStatistics":false}""", onDisk, checkInsGoToTestServer: false))!;
        Assert.Equal("2026-12-14", (string?)unchecked_["lastCheckInDayTest"]);
        Assert.Null(unchecked_["checkInDayNumberTest"]);
        Assert.Null(unchecked_["checkInDayNumberDayTest"]);
    }

    // Nothing differing, the text written is the very text serialized; a file that cannot be parsed changes nothing either.
    [Fact]
    public void A_save_with_nothing_of_the_other_service_to_take_writes_the_text_as_serialized()
    {
        const string text = "{\n  \"region\": \"PAL\",\n  \"lastCheckInDayTest\": \"2026-12-14\"\n}";

        Assert.Same(text, UserSettings.WithOtherServicesCheckIn(text, """{"lastCheckInDayTest":"2026-12-14"}""", checkInsGoToTestServer: false));
        Assert.Same(text, UserSettings.WithOtherServicesCheckIn(text, "{ not json", checkInsGoToTestServer: false));
    }

    // A number the settings cannot keep would be a new one at every launch, and the service counts each new number as another
    // installation (code review, 2026-12-12): so when the write fails - here a settings file in a folder that does not exist -
    // there is none, and the service counts the check-in by connection and setup, as an older CRT's.
    [Fact]
    public async Task No_day_number_is_handed_out_that_the_settings_could_not_keep()
    {
        this.LoadSettings("{}");
        string missingFolder = Path.Combine(this.thisWorkspace.Root, "no such folder");
        UserSettings.LoadFrom(Path.Combine(missingFolder, "settings.json"));

        Assert.Null(await UserSettings.CheckInDayNumberForAsync("2026-12-12"));
        Assert.Null(await UserSettings.CheckInDayNumberForAsync("2026-12-12"));

        // The failed write waits to be tried again (code review, 2026-12-12): let it land now, or its retry would log a failure
        // during whichever test runs next - and one of them counts such lines.
        Directory.CreateDirectory(missingFolder);
        UserSettings.Flush();
        Assert.False(UserSettings.IsWritePendingForTests);
    }

    [Fact]
    public void An_empty_settings_file_yields_documented_defaults()
    {
        this.LoadSettings("{}");

        Assert.Equal("PAL", UserSettings.Region);
        Assert.Equal("Light", UserSettings.ThemeVariant);
        Assert.Equal(5025, UserSettings.OscilloscopePort);
        Assert.Equal("192.168.0.100", UserSettings.OscilloscopeHost);
        Assert.True(UserSettings.SchematicsShowZones);
        Assert.True(UserSettings.SchematicsShowOppositeSideTraces);
        Assert.False(UserSettings.BlinkSelected);
        Assert.True(UserSettings.EnableNetworkConnectedOscilloscopeTab);
        Assert.True(UserSettings.EnableMiniproExperimentalMode);
        Assert.False(UserSettings.EnableMiniproExperimentalDemoMode);
        Assert.True(UserSettings.EnableWorklog);
        Assert.Equal("CurrentBoard", UserSettings.WorkbooksScope);
        Assert.False(UserSettings.DetachSchematicsThumbnails);
        Assert.False(UserSettings.RememberThumbnailWindowSettingsPerBoard);
        Assert.False(UserSettings.ViewOfficialPublishedOnly);
        Assert.False(UserSettings.EnableMaintainerTab);
        Assert.False(UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting);
        Assert.Equal(BoardTableRowKinds.None, UserSettings.MaintainerTableFilter);
        Assert.False(UserSettings.MaintainerCompareSources);
    }

    // ---------------------------------------------------------------- an unreadable file
    //
    // Code review, 2026-10-13: any failure used to mean "defaults", silently, and the first setting
    // changed afterwards (the board shown at launch is one) saved those defaults over the file - so
    // one bad byte cost every preference for good, with nothing said.

    private string WriteSettingsFile(string json)
    {
        string path = this.thisWorkspace.Path_(Guid.NewGuid().ToString("N") + ".json");
        File.WriteAllText(path, json);
        return path;
    }

    private static string[] CorruptCopiesOf(string path) =>
        Directory.GetFiles(Path.GetDirectoryName(path)!, Path.GetFileName(path) + ".corrupt-*");

    [Fact]
    public void A_settings_file_that_cannot_be_parsed_is_kept_aside_and_CRT_starts_on_defaults()
    {
        this.LoadSettings("""{"region": "NTSC"}""");
        string path = this.WriteSettingsFile("""{"region": "NTSC", "theme": """);

        UserSettings.LoadFrom(path);

        // Defaults - not the settings loaded before, nor anything half-read from the bad file.
        Assert.Equal("PAL", UserSettings.Region);

        string kept = Assert.Single(CorruptCopiesOf(path));
        Assert.Equal("""{"region": "NTSC", "theme": """, File.ReadAllText(kept));
        Assert.Matches(@"\.corrupt-\d{8}-\d{6}$", kept);

        Assert.NotNull(UserSettings.UnreadableSettings);
        Assert.Equal(path, UserSettings.UnreadableSettings!.Path);
        Assert.Equal(kept, UserSettings.UnreadableSettings.KeptAs);
        Assert.Contains($"[{kept}]", UserSettings.UnreadableSettings.NoticeText, StringComparison.Ordinal);
    }

    [Fact]
    public void A_setting_changed_after_an_unreadable_file_never_writes_over_the_kept_copy()
    {
        string path = this.WriteSettingsFile("not json at all");

        UserSettings.LoadFrom(path);
        UserSettings.Region = "NTSC";

        string kept = Assert.Single(CorruptCopiesOf(path));
        Assert.Equal("not json at all", File.ReadAllText(kept));

        // The new settings live where the old file was, and read back.
        Assert.Equal("NTSC", ReadJson(path)["region"]!.GetValue<string>());
    }

    [Fact]
    public void A_file_that_holds_no_settings_counts_as_unreadable()
    {
        string path = this.WriteSettingsFile("null");

        UserSettings.LoadFrom(path);

        Assert.Single(CorruptCopiesOf(path));
        Assert.NotNull(UserSettings.UnreadableSettings);
    }

    [Fact]
    public void A_readable_settings_file_reports_nothing_unreadable()
    {
        string path = this.WriteSettingsFile("garbage");
        UserSettings.LoadFrom(path);
        Assert.NotNull(UserSettings.UnreadableSettings);

        this.LoadSettings("""{"region": "NTSC"}""");

        Assert.Null(UserSettings.UnreadableSettings);
        Assert.Equal("NTSC", UserSettings.Region);
    }

    // A second unreadable file in the same second does not take the first one's name.
    [Fact]
    public void Setting_aside_twice_in_the_same_second_keeps_both_files()
    {
        var now = new DateTime(2026, 10, 13, 9, 15, 0);
        string first = this.WriteSettingsFile("first");
        string second = first + ".corrupt-20261013-091500";
        File.WriteAllText(second, "earlier copy");

        string? kept = UserSettings.SetAsideUnreadableFile(first, now);

        Assert.Equal(second + "-2", kept);
        Assert.Equal("first", File.ReadAllText(kept!));
        Assert.Equal("earlier copy", File.ReadAllText(second));
    }

    // A file that cannot be moved aside is left where it is - and then NOTHING may be written over
    // it this session: no setting saved, whatever the user changes.
    [Fact]
    public void An_unparsable_file_that_cannot_be_moved_aside_is_never_written_over()
    {
        string path = this.WriteSettingsFile("{ broken");
        Action<string, string> realMove = UserSettings.MoveSettingsFile;
        UserSettings.MoveSettingsFile = (_, _) => throw new IOException("in use");

        try
        {
            UserSettings.LoadFrom(path);
        }
        finally
        {
            UserSettings.MoveSettingsFile = realMove;
        }

        UserSettings.Region = "NTSC";
        UserSettings.SetLastHardware("Commodore 64");

        Assert.Equal("{ broken", ReadSaved(path));
        Assert.Empty(CorruptCopiesOf(path));
        Assert.Null(UserSettings.UnreadableSettings!.KeptAs);
        Assert.Contains($"[{path}]", UserSettings.UnreadableSettings.NoticeText, StringComparison.Ordinal);
        Assert.Contains("not saved", UserSettings.UnreadableSettings.NoticeText, StringComparison.Ordinal);
    }

    // A file that cannot even be READ (another program holds it) may be perfectly good: it is not
    // moved, and not written over.
    [Fact]
    public void A_settings_file_that_cannot_be_read_is_left_alone_and_never_written_over()
    {
        string path = this.WriteSettingsFile("""{"region": "NTSC"}""");
        Func<string, string> realRead = UserSettings.ReadSettingsText;
        UserSettings.ReadSettingsText = _ => throw new IOException("locked");

        try
        {
            UserSettings.LoadFrom(path);
        }
        finally
        {
            UserSettings.ReadSettingsText = realRead;
        }

        Assert.Equal("PAL", UserSettings.Region);

        UserSettings.Region = "NTSC";
        UserSettings.SetLastHardware("Commodore 64");

        Assert.Equal("""{"region": "NTSC"}""", ReadSaved(path));
        Assert.Empty(CorruptCopiesOf(path));
        Assert.Null(UserSettings.UnreadableSettings!.KeptAs);
    }

    // Captures used to default to the data folder itself, which the orphan cleanup empties of
    // every file no manifest lists (code review, 2026-10-13). The default is beside it now, where
    // the Workbooks and Drafts folders are.
    [Fact]
    public void The_default_oscilloscope_image_folder_is_beside_the_data_folder_not_in_it()
    {
        this.LoadSettings("{}");

        string folder = UserSettings.OscilloscopeImageFolder;
        string dataRoot = Path.Combine(DataManager.AppFolder, AppConfig.DataFolderName);

        Assert.Equal(UserSettings.DefaultOscilloscopeImageFolder, folder);
        Assert.Equal("Oscilloscope images", Path.GetFileName(folder));
        Assert.Equal(Path.GetDirectoryName(dataRoot), Path.GetDirectoryName(folder));
        Assert.False(OscilloscopeCaptureRelocation.IsSameOrInside(folder, dataRoot));
    }

    [Fact]
    public void A_chosen_oscilloscope_image_folder_wins_over_the_default()
    {
        string chosen = Path.Combine(Path.GetTempPath(), "scope-shots");
        this.LoadSettings("{}");

        UserSettings.OscilloscopeImageFolder = chosen;

        Assert.Equal(chosen, UserSettings.OscilloscopeImageFolder);
    }

    // ###########################################################################################
    // A folder CRT 3.x or 4.0 stored is still read, and still in the file after this CRT has saved it (owner decision,
    // 2026-12-19: the setting's controls went, the stored folder did not). The old captures in it are kept from the orphan
    // cleanup by it, and a CRT 3.x or 4.0 on the same computer saves into it.
    // ###########################################################################################
    [Fact]
    public void A_stored_oscilloscope_image_folder_is_read_and_kept_though_no_control_shows_it()
    {
        string chosen = Path.Combine(Path.GetTempPath(), "scope-shots");
        string path = this.LoadSettings(new JsonObject { ["oscilloscopeImageFolder"] = chosen }.ToJsonString());

        UserSettings.SetLastHardware("Commodore 64");

        Assert.Equal(chosen, UserSettings.OscilloscopeImageFolder);
        Assert.Equal(chosen, (string?)ReadJson(path)["oscilloscopeImageFolder"]);
        Assert.Equal("Commodore 64", (string?)ReadJson(path)["lastHardware"]);
    }

    [Fact]
    public void View_official_published_only_defaults_to_off()
    {
        // Opt-in, unlike EnableWorklog: a draft that exists should normally be VISIBLE (that is
        // the entire point of drafting locally rather than blind), so an existing user upgrading
        // into this setting must not suddenly have every draft hidden.
        this.LoadSettings("{}");

        Assert.False(UserSettings.ViewOfficialPublishedOnly);
    }

    [Fact]
    public void Turning_view_official_published_only_on_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.ViewOfficialPublishedOnly = true;

        Assert.True(ReadJson(path)["viewOfficialPublishedOnly"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.ViewOfficialPublishedOnly);
    }

    [Fact]
    public void The_two_external_tooling_toggles_are_opt_out_but_the_demo_mode_is_opt_in()
    {
        // The two "External tooling availability" toggles default to TRUE, unlike most flags here,
        // because they gate whether a whole feature is offered at all: the "Oscilloscope" tab and
        // the MiniPro IC-test affordance in the component popup. An existing user upgrading into
        // these settings has no key in their file and must keep the features they already had.
        //
        // The MiniPro demo mode next to them is the opposite - it simulates a programmer that is
        // not attached, is only useful for CRT development, and so stays opt-in.
        this.LoadSettings("{}");

        Assert.True(UserSettings.EnableNetworkConnectedOscilloscopeTab);
        Assert.True(UserSettings.EnableMiniproExperimentalMode);
        Assert.False(UserSettings.EnableMiniproExperimentalDemoMode);
    }

    [Fact]
    public void The_worklog_toggle_is_opt_out_like_the_other_feature_gates()
    {
        // Same reasoning as the two "External tooling availability" toggles above: this gates
        // whether the worklog bar is offered at all, so an existing user upgrading into this
        // setting - no key in their file yet - must see the feature already turned on.
        this.LoadSettings("{}");

        Assert.True(UserSettings.EnableWorklog);
    }

    [Fact]
    public void An_explicit_false_beats_an_opt_out_default()
    {
        // The whole point of a default-true setting is that the stored false must win, otherwise
        // the feature switches itself back on at the next launch.
        this.LoadSettings("""
        {
          "enableNetworkConnectedOscilloscopeTab": false,
          "enableMiniproExperimentalMode": false,
          "enableWorklog": false
        }
        """);

        Assert.False(UserSettings.EnableNetworkConnectedOscilloscopeTab);
        Assert.False(UserSettings.EnableMiniproExperimentalMode);
        Assert.False(UserSettings.EnableWorklog);
    }

    [Fact]
    public void Turning_the_network_connected_oscilloscope_tab_off_persists_and_survives_a_reload()
    {
        // The false value must actually reach the file - a default-true setting that is not
        // written back would silently re-enable the tab on the next launch.
        string path = this.LoadSettings("{}");

        UserSettings.EnableNetworkConnectedOscilloscopeTab = false;

        Assert.False(ReadJson(path)["enableNetworkConnectedOscilloscopeTab"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.EnableNetworkConnectedOscilloscopeTab);
    }

    [Fact]
    public void Turning_detach_schematics_thumbnails_on_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.DetachSchematicsThumbnails = true;

        Assert.True(ReadJson(path)["detachSchematicsThumbnails"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.DetachSchematicsThumbnails);
    }

    [Fact]
    public void Turning_the_worklog_bar_off_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.EnableWorklog = false;

        Assert.False(ReadJson(path)["enableWorklog"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.EnableWorklog);
    }

    // "Wrap text" in the board tables was a remembered choice for one day (2026-10-04), until the
    // cells always wrapped (owner request). A settings file still carrying it loads like any other,
    // keeping everything else it says, and the next save leaves the retired key out.
    [Fact]
    public void A_settings_file_still_carrying_the_retired_table_wrap_choice_loads_and_drops_it_on_save()
    {
        string path = this.LoadSettings("""{ "tableWrapText": true, "enableWorklog": false }""");

        Assert.False(UserSettings.EnableWorklog);

        UserSettings.EnableWorklog = true;

        Assert.Null(ReadJson(path)["tableWrapText"]);
        Assert.True(ReadJson(path)["enableWorklog"]!.GetValue<bool>());
    }

    // The Maintainer tab is OFF until a maintainer turns it on: almost nobody running CRT has a
    // maintainer account, and a tab opening on a sign-in screen they cannot use would only confuse.
    [Fact]
    public void Turning_the_maintainer_tab_on_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.EnableMaintainerTab = true;

        Assert.True(ReadJson(path)["enableMaintainerTab"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.EnableMaintainerTab);
    }

    // ###########################################################################################
    // "Hide the Maintainer tab while no work is waiting for me" (owner request, 2026-10-01). OFF by
    // default, so an existing maintainer's tab does not start disappearing on them after an update
    // - the rule it feeds is MaintainerModes.TabIsShown.
    // ###########################################################################################
    [Fact]
    public void Hiding_the_maintainer_tab_until_work_waits_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        Assert.False(UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting);

        UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting = true;

        Assert.True(ReadJson(path)["showMaintainerTabOnlyWhenWorkWaiting"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting);
    }

    // The Maintainer tab's table remembers its filter - "Show changes only", which the separate
    // maintainer application kept in a file of its own until 2026-09-29, and the colour-key pills
    // picked since 2026-10-02 - by NAME, so a kind added later cannot change what was saved.
    [Fact]
    public void The_maintainer_tables_filter_persists_by_name_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.MaintainerTableFilter = BoardTableRowKinds.Added | BoardTableRowKinds.Errors;

        Assert.Equal("Added,Errors", ReadJson(path)["maintainerTableFilter"]!.GetValue<string>());

        UserSettings.LoadFrom(path);
        Assert.Equal(BoardTableRowKinds.Added | BoardTableRowKinds.Errors, UserSettings.MaintainerTableFilter);

        UserSettings.MaintainerTableFilter = BoardTableRowKinds.None;

        UserSettings.LoadFrom(path);
        Assert.Equal(BoardTableRowKinds.None, UserSettings.MaintainerTableFilter);
    }

    // The Boards screen's "Compare sources" is kept as last ticked (owner request, 2026-10-09: "do
    // keep the checkbox as last state") - and a false is written, so unticking survives too.
    [Fact]
    public void Compare_sources_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.MaintainerCompareSources = true;

        Assert.True(ReadJson(path)["maintainerCompareSources"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.MaintainerCompareSources);

        UserSettings.MaintainerCompareSources = false;

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.MaintainerCompareSources);
    }

    // ###########################################################################################
    // A "Show changes only" saved before the pills became the filter reads as the same rows - the
    // change pills together - and is gone from the file once the filter is next written.
    // ###########################################################################################
    [Fact]
    public void A_saved_show_changes_only_reads_as_the_change_pills()
    {
        string path = this.LoadSettings("{\"maintainerShowChangesOnly\":true}");

        Assert.Equal(BoardTableRowFilter.Changes, UserSettings.MaintainerTableFilter);

        UserSettings.MaintainerTableFilter = BoardTableRowKinds.Errors;

        Assert.Null(ReadJson(path)["maintainerShowChangesOnly"]);
        Assert.Equal(BoardTableRowKinds.Errors, UserSettings.MaintainerTableFilter);
    }

    // The submission and the BETA board the Maintainer tab's two queues were last on (2026-09-30),
    // which they open on after a restart - and nothing at all until one has been looked at.
    [Fact]
    public void The_maintainer_queues_last_entries_persist_and_survive_a_reload()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.MaintainerLastSubmissionId);
        Assert.Null(UserSettings.MaintainerLastBetaBoardId);
        Assert.Null(ReadJson(path)["maintainerLastSubmissionId"]);

        UserSettings.MaintainerLastSubmissionId = 41;
        UserSettings.MaintainerLastBetaBoardId = "Commodore/C128/310378";

        Assert.Equal(41, ReadJson(path)["maintainerLastSubmissionId"]!.GetValue<long>());
        Assert.Equal("Commodore/C128/310378", ReadJson(path)["maintainerLastBetaSystemId"]!.GetValue<string>());

        UserSettings.LoadFrom(path);
        Assert.Equal(41, UserSettings.MaintainerLastSubmissionId);
        Assert.Equal("Commodore/C128/310378", UserSettings.MaintainerLastBetaBoardId);
    }

    // The board the Boards screen was last on (2026-10-04), which the tab opens on when nothing
    // waits in either queue - after a restart too.
    //
    // Saved under the name it had before "system" became "board" (owner decision, 2026-10-09), and
    // so is the BETA queue's in the test above: a settings file already on a maintainer's machine keeps
    // its place without a migration.
    [Fact]
    public void The_maintainer_tabs_last_board_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.MaintainerLastBoardId);
        Assert.Null(ReadJson(path)["maintainerLastSystemId"]);

        UserSettings.MaintainerLastBoardId = "Commodore/C64/250407";

        Assert.Equal("Commodore/C64/250407", ReadJson(path)["maintainerLastSystemId"]!.GetValue<string>());

        UserSettings.LoadFrom(path);
        Assert.Equal("Commodore/C64/250407", UserSettings.MaintainerLastBoardId);
    }

    [Fact]
    public void Allowing_beta_version_notifications_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        Assert.False(UserSettings.ShowDevelopmentVersionNotification); // Default is false

        UserSettings.ShowDevelopmentVersionNotification = true;

        Assert.True(ReadJson(path)["showDevelopmentVersionNotification"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.ShowDevelopmentVersionNotification);
    }

    [Fact]
    public void Allowing_alpha_version_notifications_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        Assert.False(UserSettings.AllowAlphaVersionNotification); // Default is false

        UserSettings.AllowAlphaVersionNotification = true;

        Assert.True(ReadJson(path)["allowAlphaVersionNotification"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.AllowAlphaVersionNotification);
    }

    [Fact]
    public void Worklog_comments_and_work_done_sort_order_default_to_newest_first()
    {
        // Matches the worklog entry editor's own in-memory default from before this was persisted,
        // so an existing user upgrading into this setting sees no change in behaviour.
        this.LoadSettings("{}");

        Assert.True(UserSettings.WorklogCommentsSortNewestFirst);
        Assert.True(UserSettings.WorklogWorkDoneSortNewestFirst);
    }

    [Fact]
    public void Switching_the_worklog_comments_sort_order_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorklogCommentsSortNewestFirst = false;

        Assert.False(ReadJson(path)["worklogCommentsSortNewestFirst"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.WorklogCommentsSortNewestFirst);
    }

    [Fact]
    public void Switching_the_worklog_work_done_sort_order_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorklogWorkDoneSortNewestFirst = false;

        Assert.False(ReadJson(path)["worklogWorkDoneSortNewestFirst"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.WorklogWorkDoneSortNewestFirst);
    }

    [Fact]
    public void The_two_worklog_sort_orders_are_independent()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorklogCommentsSortNewestFirst = false;

        Assert.True(UserSettings.WorklogWorkDoneSortNewestFirst);

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.WorklogCommentsSortNewestFirst);
        Assert.True(UserSettings.WorklogWorkDoneSortNewestFirst);
    }

    [Fact]
    public void Worklog_show_entries_checkbox_defaults_to_checked()
    {
        this.LoadSettings("{}");

        Assert.True(UserSettings.WorklogShowEntriesChecked);
    }

    [Fact]
    public void Unchecking_the_worklog_show_entries_checkbox_persists_and_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorklogShowEntriesChecked = false;

        Assert.False(ReadJson(path)["worklogShowEntriesChecked"]!.GetValue<bool>());

        UserSettings.LoadFrom(path);
        Assert.False(UserSettings.WorklogShowEntriesChecked);
    }

    [Fact]
    public void Values_present_in_the_file_are_read()
    {
        this.LoadSettings("""
        {
          "region": "NTSC",
          "theme": "Dark",
          "oscilloscopePort": 1234,
          "blinkSelected": true
        }
        """);

        Assert.Equal("NTSC", UserSettings.Region);
        Assert.Equal("Dark", UserSettings.ThemeVariant);
        Assert.Equal(1234, UserSettings.OscilloscopePort);
        Assert.True(UserSettings.BlinkSelected);
    }

    [Fact]
    public void A_malformed_settings_file_falls_back_to_defaults_instead_of_throwing()
    {
        // A hand-edited or truncated settings file must not stop the app from starting.
        this.LoadSettings("{ this is not json");

        Assert.Equal("PAL", UserSettings.Region);
    }

    [Fact]
    public void A_missing_settings_file_is_not_an_error()
    {
        string path = this.thisWorkspace.Path_("does-not-exist.json");

        Exception? thrown = Record.Exception(() => UserSettings.LoadFrom(path));

        Assert.True(thrown is null);
    }

    // ----------------------------------------------------------------- persistence

    [Fact]
    public void Setting_a_value_writes_it_to_the_settings_file_immediately()
    {
        // There is no explicit Save button: every setter persists.
        string path = this.LoadSettings("{}");

        UserSettings.Region = "NTSC";

        Assert.Equal("NTSC", ReadJson(path)["region"]!.GetValue<string>());
    }

    [Fact]
    public void A_persisted_value_survives_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.OscilloscopePort = 4242;
        UserSettings.LoadFrom(path);

        Assert.Equal(4242, UserSettings.OscilloscopePort);
    }

    [Fact]
    public void A_short_circuiting_setter_does_not_rewrite_the_file_for_an_unchanged_value()
    {
        string path = this.LoadSettings("""{"interactiveCadTraceHoverMode": "Always"}""");
        DateTime before = MarkFileAsOld(path);

        UserSettings.InteractiveCadTraceHoverMode = "Always";
        UserSettings.Flush();

        Assert.Equal(before, File.GetLastWriteTimeUtc(path));
    }

    // ###########################################################################################
    // InteractiveCadTraceHoverMode and SetLastHardware return early when the value has not changed, while
    // BlinkSelected (and several like it) save regardless - and wrote the whole file again until 2026-11-16.
    // Since the settings are written a moment later (DeferredTextFile), a save whose text is the one written
    // last writes nothing, whichever setter it came from: re-applying UI state does no disk I/O. (It still
    // logs a "Setting changed" line that changed nothing.)
    // ###########################################################################################
    [Fact]
    public void An_unchanged_value_never_rewrites_the_file_whichever_setter_saves_it()
    {
        // Written once as CRT writes it - a load writes nothing (since 2026-11-17, when seeding the "User preference" theme's
        // colors went), so the file is CRT's own only after a change.
        string path = this.LoadSettings("""{"blinkSelected": false}""");
        UserSettings.BlinkSelected = true;
        UserSettings.Flush();
        DateTime before = MarkFileAsOld(path);

        UserSettings.BlinkSelected = true;
        UserSettings.Flush();

        Assert.Equal(before, File.GetLastWriteTimeUtc(path));

        // A change is written.
        UserSettings.BlinkSelected = false;
        UserSettings.Flush();

        Assert.NotEqual(before, File.GetLastWriteTimeUtc(path));
    }

    // ###########################################################################################
    // *** THE SETTINGS ARE WRITTEN A MOMENT LATER, OFF THE UI THREAD (2026-11-16, performance walkthrough). *** A board
    // switch wrote the whole file one to four times on the UI thread. A change is serialized at once and written
    // AppConfig.SettingsWriteDelay later - several changes in that moment as one write - and Flush writes it at once,
    // as CRT ends, and before another file is loaded.
    // ###########################################################################################
    // (How the writes wait and join is DeferredTextFileTests' - with a delay no slow machine can outlast.)
    [Fact]
    public void Changes_waiting_to_be_written_are_written_at_once_when_flushed()
    {
        string path = this.LoadSettings("{}");

        UserSettings.Region = "NTSC";
        UserSettings.SetLastHardware("Commodore 64");
        UserSettings.Flush();

        Assert.False(UserSettings.IsWritePendingForTests);
        Assert.Equal("NTSC", JsonNode.Parse(File.ReadAllText(path))!["region"]!.GetValue<string>());
        Assert.Equal("Commodore 64", JsonNode.Parse(File.ReadAllText(path))!["lastHardware"]!.GetValue<string>());
    }

    [Fact]
    public void A_change_is_written_by_itself_once_the_moment_has_passed()
    {
        string path = this.LoadSettings("{}");

        UserSettings.Region = "NTSC";

        DateTime giveUp = DateTime.UtcNow.AddSeconds(10);

        while (UserSettings.IsWritePendingForTests && DateTime.UtcNow < giveUp)
        {
            Thread.Sleep(20);
        }

        Assert.False(UserSettings.IsWritePendingForTests, "The settings were not written within ten seconds");
        Assert.Equal("NTSC", ReadJson(path)["region"]!.GetValue<string>());
    }

    // What waits for one file is written to it before another is loaded - never into the next one.
    [Fact]
    public void Loading_another_file_writes_what_waits_for_the_one_before()
    {
        string first = this.LoadSettings("{}");
        UserSettings.Region = "NTSC";

        string second = this.LoadSettings("{}");

        Assert.Equal("NTSC", JsonNode.Parse(File.ReadAllText(first))!["region"]!.GetValue<string>());

        // The second file never got the first's change (a load writes nothing since the "User preference" theme's colors
        // went, 2026-11-17 - the file is as it was put there).
        Assert.Null(ReadJson(second)["region"]);
        Assert.Equal("PAL", UserSettings.Region);
    }

    /// <summary>Backdates the file so a rewrite is unambiguous rather than a timer-resolution race.</summary>
    private static DateTime MarkFileAsOld(string path)
    {
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(-5));
        return File.GetLastWriteTimeUtc(path);
    }

    [Fact]
    public void The_written_file_is_valid_indented_json()
    {
        string path = this.LoadSettings("{}");

        UserSettings.Region = "NTSC";

        string json = ReadSaved(path);
        Assert.Contains("\n", json);
        Exception? thrown = Record.Exception(() => JsonDocument.Parse(json));
        Assert.True(thrown is null, "the settings file must stay parseable");
    }

    [Fact]
    public void Unknown_properties_in_the_file_do_not_break_loading()
    {
        // A settings file written by a newer build must still load in an older one.
        this.LoadSettings("""{"region": "NTSC", "somethingFromTheFuture": 42}""");

        Assert.Equal("NTSC", UserSettings.Region);
    }

    // ------------------------------------------------------------- atomic saving
    //
    // Save must never write the settings file in place: an in-place write truncates first, so a
    // crash, power loss or full disk in that window destroys EVERY preference at once, and the
    // next launch silently falls back to defaults. Save therefore writes a sibling ".tmp" file
    // and swaps it over the real one (the same pattern OnlineServices.DownloadFileAsync uses).
    // A hard crash mid-write cannot be forced from a unit test, so these tests pin the two
    // observable halves of that mechanism instead: the swap (not an in-place write) is what
    // touches the real file, and a temp left behind by a crash is harmless and cleaned up.

    [Fact]
    public void Saving_succeeds_while_another_handle_reads_the_settings_file()
    {
        // Backup tools, sync clients and antivirus scanners read the settings file while the app
        // runs. On Windows an in-place rewrite needs write access and dies on a sharing
        // violation, silently losing the change; the atomic swap only needs to replace the name,
        // which a read-sharing handle permits. (Unix does not enforce sharing modes, so there
        // this documents the swap; on Windows it proves it.)
        string path = this.LoadSettings("""{"region": "PAL"}""");

        using (new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
        {
            UserSettings.Region = "NTSC";
        }

        UserSettings.LoadFrom(path);
        Assert.Equal("NTSC", UserSettings.Region);
    }

    [Fact]
    public void A_leftover_temp_file_from_a_crashed_save_is_harmless_and_cleaned_up()
    {
        // A crash between writing the temp and swapping it in leaves "<settings>.tmp" behind
        // while the real file stays intact. The next load must read the real file, and the next
        // save must clear the leftover away instead of accumulating it forever.
        string path = this.LoadSettings("""{"region": "NTSC"}""");
        string tempPath = path + ".tmp";
        File.WriteAllText(tempPath, "{ garbage from a crashed save");

        UserSettings.LoadFrom(path);
        Assert.Equal("NTSC", UserSettings.Region);

        UserSettings.OscilloscopePort = 4242;
        UserSettings.Flush();

        Assert.False(File.Exists(tempPath), "a successful save must leave no .tmp file behind");
        Assert.Equal(4242, ReadJson(path)["oscilloscopePort"]!.GetValue<int>());
    }

    [Fact]
    public void A_save_that_cannot_complete_leaves_the_previous_settings_file_intact()
    {
        // Fail closed: blocking the temp path (a directory squats on the name) makes the save
        // fail before the swap, so the real file must still hold the old, parseable content.
        string path = this.LoadSettings("""{"region": "NTSC"}""");
        Directory.CreateDirectory(path + ".tmp");

        UserSettings.Region = "PAL";   // save fails silently - logged, not thrown

        Assert.Equal("NTSC", ReadJson(path)["region"]!.GetValue<string>());
    }

    // ------------------------------------------------------------- per-board values

    [Fact]
    public void An_unset_board_splitter_ratio_is_reported_as_absent()
    {
        this.LoadSettings("{}");

        Assert.False(UserSettings.HasSchematicsSplitterRatio("C64/250407"));
    }

    [Fact]
    public void A_board_splitter_ratio_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetSchematicsSplitterRatio("C64/250407", 0.375);
        UserSettings.LoadFrom(path);

        Assert.True(UserSettings.HasSchematicsSplitterRatio("C64/250407"));
        Assert.Equal(0.375, UserSettings.GetSchematicsSplitterRatio("C64/250407"));
    }

    [Fact]
    public void Board_settings_are_kept_apart_per_board()
    {
        this.LoadSettings("{}");

        UserSettings.SetSchematicsSplitterRatio("C64/250407", 0.25);
        UserSettings.SetSchematicsSplitterRatio("Plus4/310163", 0.75);

        Assert.Equal(0.25, UserSettings.GetSchematicsSplitterRatio("C64/250407"));
        Assert.Equal(0.75, UserSettings.GetSchematicsSplitterRatio("Plus4/310163"));
    }

    [Fact]
    public void The_last_schematic_round_trips_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetLastSchematicForBoard("C64/250407", "Sheet 3");
        UserSettings.LoadFrom(path);

        Assert.Equal("Sheet 3", UserSettings.GetLastSchematicForBoard("C64/250407"));
        Assert.Null(UserSettings.GetLastSchematicForBoard("Plus4/310163"));
    }

    [Fact]
    public void A_blank_board_key_is_ignored_by_the_per_board_setters()
    {
        this.LoadSettings("{}");

        Exception? thrown = Record.Exception(() =>
            UserSettings.SetSchematicsSplitterRatio("   ", 0.5));

        Assert.True(thrown is null);
        Assert.False(UserSettings.HasSchematicsSplitterRatio("   "));
    }

    [Fact]
    public void Selected_categories_round_trip_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetSelectedCategories("C64/250407", new List<string> { "IC", "Capacitor" });
        UserSettings.LoadFrom(path);

        Assert.Equal(new[] { "IC", "Capacitor" }, UserSettings.GetSelectedCategories("C64/250407"));
        Assert.Null(UserSettings.GetSelectedCategories("Plus4/310163"));
    }

    // What the board had when its filter was chosen is kept with it, per board; a filter saved before
    // this was kept has none.
    [Fact]
    public void The_categories_seen_when_a_filter_was_chosen_round_trip_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetSelectedCategories("C64/250407", new List<string> { "IC" }, ["IC", "Capacitor"]);
        UserSettings.SetSelectedCategories("Plus4/310163", new List<string> { "IC" });
        UserSettings.LoadFrom(path);

        Assert.Equal(new[] { "IC", "Capacitor" }, UserSettings.GetSeenCategories("C64/250407"));
        Assert.Null(UserSettings.GetSeenCategories("Plus4/310163"));
    }

    // ###########################################################################################
    // "Board: Categories" moved a category's components under another (code review, 2026-11-01): shown
    // before, they stay shown. The old name stays in the list too, so an Undo finds it ticked; a category
    // the filter hid stays hidden, and one it does not know has nothing to follow.
    // ###########################################################################################
    [Fact]
    public void A_category_moved_keeps_its_components_shown()
    {
        this.LoadSettings("{}");

        UserSettings.SetSelectedCategories("C64/250407", new List<string> { "IC" }, ["IC", "Capacitor", "Resistor"]);

        UserSettings.FollowCategoryMove("C64/250407", "IC", "capacitor");
        Assert.Equal(new[] { "IC", "capacitor" }, UserSettings.GetSelectedCategories("C64/250407"));

        UserSettings.FollowCategoryMove("C64/250407", "Resistor", "Chip");
        Assert.Equal(new[] { "IC", "capacitor" }, UserSettings.GetSelectedCategories("C64/250407"));

        UserSettings.FollowCategoryMove("Plus4/310163", "IC", "Chip");
        Assert.Null(UserSettings.GetSelectedCategories("Plus4/310163"));
    }

    // An unlisted catalogue key defaults to checked (visible) - see CatalogueVisibility - so
    // newly synced hardware/boards/schematics show up with no migration.
    [Fact]
    public void An_unlisted_catalogue_key_is_checked_by_default()
    {
        this.LoadSettings("{}");

        Assert.True(IsCatalogueKeyChecked("Commodore 64"));
    }

    [Fact]
    public void Catalogue_key_checked_state_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetCatalogueKeyChecked("Commodore 64|250407", false);
        UserSettings.LoadFrom(path);

        Assert.False(IsCatalogueKeyChecked("Commodore 64|250407"));
        Assert.True(IsCatalogueKeyChecked("Commodore 64|KU-14194HB"));

        UserSettings.SetCatalogueKeyChecked("Commodore 64|250407", true);
        UserSettings.LoadFrom(path);

        Assert.True(IsCatalogueKeyChecked("Commodore 64|250407"));
    }

    // An unlisted catalogue key defaults to expanded - see ConfigurationCatalogueTree.
    [Fact]
    public void An_unlisted_catalogue_key_is_expanded_by_default()
    {
        this.LoadSettings("{}");

        Assert.False(IsCatalogueKeyCollapsed("Commodore 64"));
    }

    [Fact]
    public void Catalogue_key_collapsed_state_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetCatalogueKeyCollapsed("Commodore 64", true);
        UserSettings.LoadFrom(path);

        Assert.True(IsCatalogueKeyCollapsed("Commodore 64"));
        Assert.False(IsCatalogueKeyCollapsed("Commodore 128"));

        UserSettings.SetCatalogueKeyCollapsed("Commodore 64", false);
        UserSettings.LoadFrom(path);

        Assert.False(IsCatalogueKeyCollapsed("Commodore 64"));
    }

    // Catalogue keys are compared case-insensitively, like every other hardware/board/schematic
    // name in the app. That cannot be left to the HashSet's own comparer: System.Text.Json builds
    // its OWN set for a collection property and assigns it, throwing away the comparer the field
    // initializer declares - so a settings file written before a synced data file recased a name
    // would silently un-hide (or re-expand) that item, with no orphaned entry visible anywhere.
    //
    // Loaded straight from JSON rather than through the setters, which is exactly the path that
    // produces the ordinal set.
    [Fact]
    public void Catalogue_keys_loaded_from_disk_are_matched_case_insensitively()
    {
        this.LoadSettings(
            """
            {
              "catalogueUncheckedKeys": [ "commodore 64|250407" ],
              "catalogueCollapsedKeys": [ "commodore 64" ]
            }
            """);

        Assert.False(IsCatalogueKeyChecked("Commodore 64|250407"));
        Assert.False(IsCatalogueKeyChecked("COMMODORE 64|250407"));
        Assert.True(IsCatalogueKeyChecked("Commodore 64|KU-14194HB"));

        Assert.True(IsCatalogueKeyCollapsed("Commodore 64"));
        Assert.False(IsCatalogueKeyCollapsed("Commodore 128"));
    }

    // Unchecking through the setter and then re-checking with a DIFFERENT casing must clear the
    // stored key rather than leaving it behind - the set has to remove case-insensitively too, or
    // the item stays hidden with its checkbox showing ticked.
    [Fact]
    public void Re_checking_a_catalogue_key_in_another_casing_clears_it()
    {
        this.LoadSettings("{}");

        UserSettings.SetCatalogueKeyChecked("Commodore 64|250407", false);
        Assert.False(IsCatalogueKeyChecked("Commodore 64|250407"));

        UserSettings.SetCatalogueKeyChecked("commodore 64|250407", true);
        Assert.True(IsCatalogueKeyChecked("Commodore 64|250407"));
    }

    // The workbook the Workbooks tab "activated" (Main.ActivateWorkbook) for a board - what
    // Main.ResolveActiveWorkbookForBoard reads back to decide which workbook the worklog bar,
    // "Show worklogs" and "Add worklog" all act on, in place of the board's newest workbook.
    [Fact]
    public void Active_workbook_id_round_trips_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetActiveWorkbookId("C64/250407", 31);
        UserSettings.LoadFrom(path);

        Assert.Equal(31, UserSettings.GetActiveWorkbookId("C64/250407"));

        // A board with nothing activated has no saved id at all - that is what tells
        // ResolveActiveWorkbookForBoard to fall back to the newest workbook, rather than to
        // workbook id 0 or some other sentinel that could collide with a real id.
        Assert.Null(UserSettings.GetActiveWorkbookId("Plus4/310163"));
    }

    [Fact]
    public void Activating_a_different_workbook_for_the_same_board_overwrites_the_previous_one()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetActiveWorkbookId("C64/250407", 31);
        UserSettings.SetActiveWorkbookId("C64/250407", 42);
        UserSettings.LoadFrom(path);

        // Only the most recently activated workbook is kept per board - activating a second one
        // is a replacement, not an addition to some history of activations.
        Assert.Equal(42, UserSettings.GetActiveWorkbookId("C64/250407"));
    }

    // The Workbooks tab's two splitters (left workbook list / rest, board pane / entry list) -
    // plain app-wide pixel widths, not per-board like SchematicsSplitterRatios, since this tab's
    // layout does not depend on which board is selected. Defaults match the AXAML's own design-time
    // column widths (200 and 347) so a first run does not jump on its first save.
    [Fact]
    public void Workbooks_left_panel_width_round_trips()
    {
        string path = this.LoadSettings("{}");

        Assert.Equal(200.0, UserSettings.WorkbooksLeftPanelWidth);

        UserSettings.WorkbooksLeftPanelWidth = 260.0;
        UserSettings.LoadFrom(path);

        Assert.Equal(260.0, UserSettings.WorkbooksLeftPanelWidth);
    }

    [Fact]
    public void Workbooks_entry_list_width_round_trips()
    {
        string path = this.LoadSettings("{}");

        Assert.Equal(347.0, UserSettings.WorkbooksEntryListWidth);

        UserSettings.WorkbooksEntryListWidth = 410.0;
        UserSettings.LoadFrom(path);

        Assert.Equal(410.0, UserSettings.WorkbooksEntryListWidth);
    }

    [Fact]
    public void Schematic_order_round_trips_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetSchematicsOrder("C64/250407", new List<string> { "Sheet 2", "Sheet 1" });
        UserSettings.LoadFrom(path);

        Assert.Equal(new[] { "Sheet 2", "Sheet 1" }, UserSettings.GetSchematicsOrder("C64/250407"));
    }

    // ------------------------------------------------------- last-used selections

    [Fact]
    public void The_last_hardware_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetLastHardware("C64");
        UserSettings.LoadFrom(path);

        Assert.Equal("C64", UserSettings.GetLastHardware());
    }

    [Fact]
    public void A_blank_last_hardware_is_ignored()
    {
        this.LoadSettings("""{"lastHardware": "C64"}""");

        UserSettings.SetLastHardware("   ");

        Assert.Equal("C64", UserSettings.GetLastHardware());
    }

    [Fact]
    public void The_last_board_is_remembered_per_hardware()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetLastBoardForHardware("C64", "250407");
        UserSettings.SetLastBoardForHardware("Plus4", "310163");
        UserSettings.LoadFrom(path);

        Assert.Equal("250407", UserSettings.GetLastBoardForHardware("C64"));
        Assert.Equal("310163", UserSettings.GetLastBoardForHardware("Plus4"));
        Assert.Null(UserSettings.GetLastBoardForHardware("VIC20"));
    }

    [Fact]
    public void Hardware_lookup_is_case_insensitive()
    {
        this.LoadSettings("{}");

        UserSettings.SetLastBoardForHardware("C64", "250407");

        Assert.Equal("250407", UserSettings.GetLastBoardForHardware("c64"));
    }

    [Fact]
    public void The_last_oscilloscope_series_is_remembered_per_vendor()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetLastOscilloscopeSeriesForVendor("Rigol", "DS1000Z");
        UserSettings.LoadFrom(path);

        Assert.Equal("DS1000Z", UserSettings.GetLastOscilloscopeSeriesForVendor("Rigol"));
        Assert.Null(UserSettings.GetLastOscilloscopeSeriesForVendor("Siglent"));
    }

    // ------------------------------------------------------------- theme

    // ###########################################################################################
    // LIGHT OR DARK, NOTHING ELSE (owner request, 2026-11-17: "I want to remove the "User preference" option, and only support
    // light and dark themes"). A "UserPreference" an earlier CRT stored was the light theme with colors over it: it reads as
    // the light theme, and a theme picked afterwards is stored as picked.
    // ###########################################################################################
    [Fact]
    public void A_stored_user_preference_theme_reads_as_the_light_theme()
    {
        string path = this.LoadSettings("""{"theme": "UserPreference"}""");

        Assert.Equal("Light", UserSettings.ThemeVariant);

        UserSettings.ThemeVariant = "UserPreference";
        Assert.Equal("Light", UserSettings.ThemeVariant);

        UserSettings.ThemeVariant = "Dark";
        Assert.Equal("Dark", ReadJson(path)["theme"]!.GetValue<string>());
    }

    // ###########################################################################################
    // THE "User preference" THEME'S COLORS ARE TAKEN OUT OF THE FILE (owner request, 2026-11-17: "the user colors are also
    // somewhere in the user configuration, so should be removed from there also"): a file still holding them is written again
    // as it is loaded, without them - every other setting in it kept.
    // ###########################################################################################
    [Fact]
    public void The_retired_user_preference_colors_are_taken_out_of_the_settings_file()
    {
        string path = this.LoadSettings("""{"region": "NTSC", "userThemeColors": {"Bg": "#123456"}, "userThemeDefaultsRevision": 1}""");

        string saved = ReadSaved(path);

        Assert.DoesNotContain("userThemeColors", saved, StringComparison.Ordinal);
        Assert.DoesNotContain("userThemeDefaultsRevision", saved, StringComparison.Ordinal);
        Assert.Equal("NTSC", ReadJson(path)["region"]!.GetValue<string>());
    }

    [Fact]
    public void Only_a_file_holding_the_retired_colors_counts_as_holding_them()
    {
        Assert.True(UserSettings.HoldsRetiredSettings("""{"userThemeColors": {}}"""));
        Assert.True(UserSettings.HoldsRetiredSettings("""{"userThemeDefaultsRevision": 1}"""));
        Assert.False(UserSettings.HoldsRetiredSettings("""{"region": "PAL", "theme": "Dark"}"""));
        Assert.False(UserSettings.HoldsRetiredSettings("""{"region": "userThemeColors"}"""));
        Assert.False(UserSettings.HoldsRetiredSettings("not json"));
    }

    // ###########################################################################################
    // A settings file edited by hand with a key TWICE loads as it always did, the last one counting (code review, 2026-11-18):
    // the look for the retired colors threw on the repeated key, and the read set the whole file aside as unreadable - every
    // setting lost.
    // ###########################################################################################
    [Fact]
    public void A_settings_file_with_a_key_twice_is_read_not_set_aside()
    {
        Assert.False(UserSettings.HoldsRetiredSettings("""{"theme": "Dark", "theme": "Light"}"""));
        Assert.True(UserSettings.HoldsRetiredSettings("""{"theme": "Dark", "theme": "Light", "userThemeColors": {}}"""));

        string path = this.LoadSettings("""{"region": "NTSC", "region": "PAL", "theme": "Dark"}""");

        Assert.Null(UserSettings.UnreadableSettings);
        Assert.True(File.Exists(path));
        Assert.Equal("Dark", UserSettings.ThemeVariant);
    }

    // ###########################################################################################
    // *** WHAT CRT 3.X GOES BY IS STORED AS IT WAS (the settings file is shared with it). *** "Write a detailed log" went
    // (owner request, 2026-11-07), and so did the check of every board at launch it switched on - the Contribute tab says a
    // published board's own errors and warnings now - but CRT 3.x, reading the same file, still turns contributor mode on
    // by "contributorMode", and by the two older settings it came from. All three are written back as they were found,
    // the older pair migrated into it once and kept in step with it.
    // ###########################################################################################
    [Fact]
    public void Contributor_mode_once_on_stays_stored_under_its_name_with_the_settings_it_came_from()
    {
        string path = this.LoadSettings("""{"contributorMode": true}""");

        UserSettings.Region = "NTSC";

        JsonNode json = ReadJson(path);
        Assert.True(json["contributorMode"]!.GetValue<bool>());
        Assert.True(json["validateDataOnLaunch"]!.GetValue<bool>());
        Assert.True(json["debugLogging"]!.GetValue<bool>());
    }

    [Fact]
    public void Legacy_settings_are_migrated_into_contributor_mode_for_CRT_3()
    {
        // Before contributor mode existed, the pair of validate-on-launch + debug-logging was
        // what a contributor turned on. Those users keep their setup after upgrading.
        string path = this.LoadSettings("""{"validateDataOnLaunch": true, "debugLogging": true}""");

        UserSettings.Region = "NTSC";

        Assert.True(ReadJson(path)["contributorMode"]!.GetValue<bool>());
    }

    [Fact]
    public void Only_one_legacy_flag_does_not_turn_contributor_mode_on()
    {
        string path = this.LoadSettings("""{"validateDataOnLaunch": true, "debugLogging": false}""");

        UserSettings.Region = "NTSC";

        Assert.Null(ReadJson(path)["contributorMode"]);
        Assert.False(ReadJson(path)["validateDataOnLaunch"]!.GetValue<bool>());
    }

    [Fact]
    public void An_explicit_value_is_never_overridden_by_migration()
    {
        string path = this.LoadSettings("""
        {"contributorMode": false, "validateDataOnLaunch": true, "debugLogging": true}
        """);

        UserSettings.Region = "NTSC";

        Assert.False(ReadJson(path)["contributorMode"]!.GetValue<bool>());
        Assert.False(ReadJson(path)["validateDataOnLaunch"]!.GetValue<bool>());
    }

    // Two per-board settings were never read by anything ("contributorModeByBoard" and
    // "schematicsHoverHighlightsTracesByBoard") and were removed (code review, 2026-10-13).
    // Settings files written before still carry them: a key nothing knows must not cost the user
    // every other setting, and the next save simply leaves it out.
    [Fact]
    public void A_settings_file_with_the_removed_per_board_keys_still_loads()
    {
        string path = this.LoadSettings(
            """
            {
              "region": "NTSC",
              "contributorModeByBoard": { "C64/250407": true },
              "schematicsHoverHighlightsTracesByBoard": { "C64/250407": false }
            }
            """);

        Assert.Equal("NTSC", UserSettings.Region);

        UserSettings.Region = "PAL";

        JsonNode saved = ReadJson(path);
        Assert.Null(saved["contributorModeByBoard"]);
        Assert.Null(saved["schematicsHoverHighlightsTracesByBoard"]);
        Assert.Equal("PAL", saved["region"]!.GetValue<string>());
    }

    // ------------------------------------------------------------------- events

    [Fact]
    public void Changing_the_trace_hover_mode_raises_its_change_event()
    {
        this.LoadSettings("""{"interactiveCadTraceHoverMode": "Always"}""");

        int raised = 0;
        void Handler() => raised++;

        UserSettings.InteractiveCadTraceHoverModeChanged += Handler;
        try
        {
            UserSettings.InteractiveCadTraceHoverMode = "HoldShift";
            Assert.Equal(1, raised);

            UserSettings.InteractiveCadTraceHoverMode = "HoldShift";   // unchanged
            Assert.Equal(1, raised);
        }
        finally
        {
            UserSettings.InteractiveCadTraceHoverModeChanged -= Handler;
        }
    }

    [Theory]
    [InlineData("Disabled", "Disabled")]
    [InlineData("HoldShift", "HoldShift")]
    [InlineData("holdshift", "HoldShift")]   // matched case-insensitively...
    [InlineData("Always", "Always")]
    [InlineData("Hold shift", "Always")]     // ...but a space is NOT the same token
    [InlineData("nonsense", "Always")]       // anything unrecognised falls back to Always
    public void The_trace_hover_mode_is_normalised_to_one_of_three_tokens(string input, string expected)
    {
        this.LoadSettings("{}");

        UserSettings.InteractiveCadTraceHoverMode = input;

        Assert.Equal(expected, UserSettings.InteractiveCadTraceHoverMode);
    }

    [Theory]
    [InlineData("AllBoards", "AllBoards")]
    [InlineData("allboards", "AllBoards")]     // matched case-insensitively...
    [InlineData("CurrentHardware", "CurrentHardware")]   // the hardware shown's (2026-11-06)
    [InlineData("currenthardware", "CurrentHardware")]
    [InlineData("CurrentBoard", "CurrentBoard")]
    [InlineData("All Boards", "CurrentBoard")] // ...but a space is NOT the same token
    [InlineData("nonsense", "CurrentBoard")]   // anything unrecognised falls back to CurrentBoard
    public void The_workbooks_scope_is_normalised_to_one_of_three_tokens(string input, string expected)
    {
        this.LoadSettings("{}");

        UserSettings.WorkbooksScope = input;

        Assert.Equal(expected, UserSettings.WorkbooksScope);
    }

    [Fact]
    public void The_workbooks_scope_persists_across_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorkbooksScope = "AllBoards";

        UserSettings.LoadFrom(path);

        Assert.Equal("AllBoards", UserSettings.WorkbooksScope);
    }

    [Fact]
    public void Changing_the_workbooks_scope_raises_its_change_event_only_when_it_actually_changes()
    {
        this.LoadSettings("""{"workbooksScope": "CurrentBoard"}""");

        int raised = 0;
        void Handler() => raised++;

        UserSettings.WorkbooksScopeChanged += Handler;
        try
        {
            UserSettings.WorkbooksScope = "AllBoards";
            Assert.Equal(1, raised);

            UserSettings.WorkbooksScope = "AllBoards";   // unchanged
            Assert.Equal(1, raised);
        }
        finally
        {
            UserSettings.WorkbooksScopeChanged -= Handler;
        }
    }

    // ---------------------------------------------------------------------- worklog currency

    // An existing installation has no key in its file, and every cost it has already recorded was
    // typed as a bare number. USD is what those numbers become - the choice the Configuration tab
    // opens on until the user picks their own country.
    [Fact]
    public void The_worklog_currency_defaults_to_the_dollar()
    {
        this.LoadSettings("{}");

        Assert.Equal("USD", UserSettings.WorklogCurrencyCode);
    }

    // The getter normalises rather than trusting the stored string - settings.json is a plain file
    // a user can edit, and this code is printed beside every cost in a customer's exported PDF.
    [Theory]
    [InlineData("DKK", "DKK")]
    [InlineData("dkk", "DKK")]        // matched case-insensitively
    [InlineData("  NOK  ", "NOK")]    // and trimmed
    [InlineData("XYZ", "USD")]        // a code no country here uses falls back
    [InlineData("nonsense", "USD")]
    [InlineData("", "USD")]
    public void The_worklog_currency_is_normalised_to_a_known_code(string input, string expected)
    {
        this.LoadSettings("{}");

        UserSettings.WorklogCurrencyCode = input;

        Assert.Equal(expected, UserSettings.WorklogCurrencyCode);
    }

    // A code stored by hand in the file, not through the setter, is normalised on the way OUT too -
    // otherwise the setter's guard is the only defence and a hand-edited file bypasses it entirely.
    [Fact]
    public void A_hand_edited_currency_code_is_normalised_when_read_back()
    {
        this.LoadSettings("""{"worklogCurrencyCode": "eur"}""");

        Assert.Equal("EUR", UserSettings.WorklogCurrencyCode);
    }

    [Fact]
    public void The_worklog_currency_persists_across_a_reload()
    {
        string path = this.LoadSettings("{}");

        UserSettings.WorklogCurrencyCode = "DKK";

        UserSettings.LoadFrom(path);

        Assert.Equal("DKK", UserSettings.WorklogCurrencyCode);
    }

    // The Workbooks tab's summary strip and entry cards are built once per refresh, so they only
    // reprint their figures because this event fires. The unchanged-value guard matters for the
    // same reason WorkbooksScope's does: a rebuild is a full disk rescan and schematic re-decode,
    // and re-selecting the country already chosen must not cost one.
    [Fact]
    public void Changing_the_worklog_currency_raises_its_change_event_only_when_it_actually_changes()
    {
        this.LoadSettings("""{"worklogCurrencyCode": "USD"}""");

        int raised = 0;
        void Handler() => raised++;

        UserSettings.WorklogCurrencyChanged += Handler;
        try
        {
            UserSettings.WorklogCurrencyCode = "DKK";
            Assert.Equal(1, raised);

            UserSettings.WorklogCurrencyCode = "DKK";   // unchanged
            Assert.Equal(1, raised);

            // Same code, different case - still unchanged once normalised, so still no rebuild.
            UserSettings.WorklogCurrencyCode = "dkk";
            Assert.Equal(1, raised);
        }
        finally
        {
            UserSettings.WorklogCurrencyChanged -= Handler;
        }
    }

    // Downloaded unless somebody opts out (owner decision, 2026-12-01: "opt-out"), and kept as chosen.
    [Fact]
    public void Oscilloscope_recordings_are_downloaded_until_opted_out_of()
    {
        this.LoadSettings("{}");
        Assert.True(UserSettings.DownloadOscilloscopeRecordings);

        UserSettings.DownloadOscilloscopeRecordings = false;
        UserSettings.Flush();

        this.LoadSettings("""{"downloadOscilloscopeRecordings": false}""");
        Assert.False(UserSettings.DownloadOscilloscopeRecordings);
    }

    [Fact]
    public void Changing_check_data_on_launch_raises_its_change_event_with_the_new_value()
    {
        this.LoadSettings("""{"checkDataOnLaunch": true}""");

        bool? observed = null;
        void Handler(bool value) => observed = value;

        UserSettings.CheckDataOnLaunchChanged += Handler;
        try
        {
            UserSettings.CheckDataOnLaunch = false;
            Assert.False(observed);
        }
        finally
        {
            UserSettings.CheckDataOnLaunchChanged -= Handler;
        }
    }

    // --------------------------------------------------------- window placement

    [Fact]
    public void Window_placement_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SaveWindowPlacement(
            "Maximized", 1280, 800, 10, 20, 0, 0, 1920, 1080, 1.5);
        UserSettings.LoadFrom(path);

        JsonNode json = ReadJson(path);

        Assert.Equal("Maximized", json["windowState"]!.GetValue<string>());
        Assert.Equal(1280, json["windowWidth"]!.GetValue<double>());
        Assert.Equal(1.5, json["windowScreenScaling"]!.GetValue<double>());
        Assert.True(json["hasWindowPlacement"]!.GetValue<bool>());
    }

    [Fact]
    public void Component_info_window_layout_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SaveComponentInfoWindowLayout("Normal", 900, 500, 0.4, 120, 150, 80);

        JsonNode json = ReadJson(path);

        Assert.Equal(900, json["componentInfoWindowWidth"]!.GetValue<double>());
        Assert.Equal(0.4, json["componentInfoWindowLeftColumnRatio"]!.GetValue<double>());
        Assert.Equal(150, json["componentInfoWindowX"]!.GetValue<int>());
        Assert.Equal(80, json["componentInfoWindowY"]!.GetValue<int>());
        Assert.True(json["hasComponentInfoWindowLayout"]!.GetValue<bool>());
    }

    // "Capture from oscilloscope pin-by-pin"'s window is opened where it was left (owner request, 2026-11-20: "remember size and
    // position") - and nowhere in particular before it ever was.
    [Fact]
    public void The_baseline_capture_windows_place_round_trips_and_is_none_before_it_is_saved()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.BaselineCaptureWindowPlace);

        UserSettings.SaveBaselineCaptureWindowPlace(new WindowPlace("Maximized", 1100, 700, 40, -30));

        JsonNode json = ReadJson(path);
        Assert.True(json["hasBaselineCaptureWindowLayout"]!.GetValue<bool>());
        Assert.Equal(1100, json["baselineCaptureWindowWidth"]!.GetValue<double>());
        Assert.Equal(-30, json["baselineCaptureWindowY"]!.GetValue<int>());

        UserSettings.LoadFrom(path);
        Assert.Equal(new WindowPlace("Maximized", 1100, 700, 40, -30), UserSettings.BaselineCaptureWindowPlace);
    }

    // Its automatic run's own window too (owner request, 2026-12-02) - apart from it.
    [Fact]
    public void The_baseline_run_windows_place_round_trips_and_is_none_before_it_is_saved()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.BaselineRunWindowPlace);

        UserSettings.SaveBaselineRunWindowPlace(new WindowPlace("Normal", 1500, 880, 1920, 20));

        JsonNode json = ReadJson(path);
        Assert.True(json["hasBaselineRunWindowLayout"]!.GetValue<bool>());
        Assert.Equal(1500, json["baselineRunWindowWidth"]!.GetValue<double>());

        UserSettings.LoadFrom(path);
        Assert.Equal(new WindowPlace("Normal", 1500, 880, 1920, 20), UserSettings.BaselineRunWindowPlace);
        Assert.Null(UserSettings.BaselineCaptureWindowPlace);
    }

    // A collection's window is opened where it was left (owner request, 2026-11-28: "do save its size and position, so it will
    // open same size and place the next time the user opens it") - one place for every collection's - and nowhere in particular
    // before it ever was. Kept apart from the capture window's.
    [Fact]
    public void The_collection_windows_place_round_trips_and_is_none_before_it_is_saved()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.CollectionWindowPlace);

        UserSettings.SaveCollectionWindowPlace(new WindowPlace("Normal", 1040, 760, 120, 80));

        JsonNode json = ReadJson(path);
        Assert.True(json["hasCollectionWindowLayout"]!.GetValue<bool>());
        Assert.Equal(1040, json["collectionWindowWidth"]!.GetValue<double>());
        Assert.Equal(80, json["collectionWindowY"]!.GetValue<int>());

        UserSettings.LoadFrom(path);
        Assert.Equal(new WindowPlace("Normal", 1040, 760, 120, 80), UserSettings.CollectionWindowPlace);
        Assert.Null(UserSettings.BaselineCaptureWindowPlace);
    }

    // What "Capture as" captures into a collection (owner request, 2026-12-03): the screen until the memory was chosen - and where the
    // window replaying one was left.
    [Fact]
    public void A_collection_s_kind_of_capture_and_its_replay_window_s_place_round_trip()
    {
        string path = this.LoadSettings("{}");

        Assert.False(UserSettings.CollectionDeepCapture);
        Assert.Null(UserSettings.CollectionReplayWindowPlace);

        UserSettings.SetCollectionDeepCapture(true);
        UserSettings.SaveCollectionReplayWindowPlace(new WindowPlace("Normal", 1300, 820, 40, 60));

        JsonNode json = ReadJson(path);
        Assert.True(json["collectionDeepCapture"]!.GetValue<bool>());
        Assert.Equal(1300, json["collectionReplayWindowWidth"]!.GetValue<double>());

        UserSettings.LoadFrom(path);
        Assert.True(UserSettings.CollectionDeepCapture);
        Assert.Equal(new WindowPlace("Normal", 1300, 820, 40, 60), UserSettings.CollectionReplayWindowPlace);
        Assert.Null(UserSettings.CollectionWindowPlace);
    }

    // The format "Copy link" wrote in last (owner decision, 2026-11-28), kept by name - BBCode before any was picked, and a name
    // this CRT does not know.
    [Fact]
    public void The_collection_link_format_round_trips_by_name_and_is_BBCode_before_one_is_picked()
    {
        string path = this.LoadSettings("{}");

        Assert.Equal(CollectionLinkFormat.BbCode, UserSettings.CollectionLinkFormat);

        UserSettings.SetCollectionLinkFormat(CollectionLinkFormat.Markdown);

        Assert.Equal("Markdown", ReadJson(path)["collectionLinkFormat"]!.GetValue<string>());

        UserSettings.LoadFrom(path);
        Assert.Equal(CollectionLinkFormat.Markdown, UserSettings.CollectionLinkFormat);

        this.LoadSettings("{\"collectionLinkFormat\":\"Telegraph\"}");
        Assert.Equal(CollectionLinkFormat.BbCode, UserSettings.CollectionLinkFormat);
    }

    [Fact]
    public void Schematics_thumbnails_window_layout_round_trips()
    {
        string path = this.LoadSettings("{}");

        Assert.False(UserSettings.HasSchematicsThumbnailsWindowLayout);

        UserSettings.SaveSchematicsThumbnailsWindowLayout("Maximized", 500, 700, 60, 40);
        UserSettings.LoadFrom(path);

        JsonNode json = ReadJson(path);

        Assert.Equal("Maximized", json["schematicsThumbnailsWindowState"]!.GetValue<string>());
        Assert.Equal(500, json["schematicsThumbnailsWindowWidth"]!.GetValue<double>());
        Assert.Equal(700, json["schematicsThumbnailsWindowHeight"]!.GetValue<double>());
        Assert.Equal(60, json["schematicsThumbnailsWindowX"]!.GetValue<int>());
        Assert.Equal(40, json["schematicsThumbnailsWindowY"]!.GetValue<int>());
        Assert.True(json["hasSchematicsThumbnailsWindowLayout"]!.GetValue<bool>());

        Assert.True(UserSettings.HasSchematicsThumbnailsWindowLayout);
        Assert.Equal("Maximized", UserSettings.SchematicsThumbnailsWindowState);
        Assert.Equal(500, UserSettings.SchematicsThumbnailsWindowWidth);
        Assert.Equal(700, UserSettings.SchematicsThumbnailsWindowHeight);
        Assert.Equal(60, UserSettings.SchematicsThumbnailsWindowX);
        Assert.Equal(40, UserSettings.SchematicsThumbnailsWindowY);
    }

    // "Remember thumbnail window settings per board": a board with nothing saved yet returns null -
    // the caller's cue to start it embedded, per TabSchematics.ThumbnailsDetach.cs's own contract.
    [Fact]
    public void A_board_with_no_saved_thumbnail_window_settings_returns_null()
    {
        this.LoadSettings("{}");

        Assert.False(UserSettings.RememberThumbnailWindowSettingsPerBoard);
        Assert.Null(UserSettings.GetThumbnailWindowSettingsForBoard("C64/250407"));
    }

    [Fact]
    public void RememberThumbnailWindowSettingsPerBoard_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.RememberThumbnailWindowSettingsPerBoard = true;
        UserSettings.LoadFrom(path);

        Assert.True(UserSettings.RememberThumbnailWindowSettingsPerBoard);
    }

    [Fact]
    public void Setting_a_boards_thumbnail_window_detached_state_does_not_touch_its_layout()
    {
        this.LoadSettings("{}");

        UserSettings.SetThumbnailWindowDetachedForBoard("C64/250407", true);

        var settings = UserSettings.GetThumbnailWindowSettingsForBoard("C64/250407");

        Assert.NotNull(settings);
        Assert.True(settings!.IsDetached);
        Assert.False(settings.HasWindowLayout);
    }

    [Fact]
    public void Per_board_thumbnail_window_layout_round_trips_independently_per_board()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetThumbnailWindowDetachedForBoard("C64/250407", true);
        UserSettings.SaveThumbnailWindowLayoutForBoard("C64/250407", "Maximized", 500, 700, 60, 40);

        UserSettings.SetThumbnailWindowDetachedForBoard("Plus4/310163", false);
        UserSettings.SaveThumbnailWindowLayoutForBoard("Plus4/310163", "Normal", 320, 480, 10, 20);

        UserSettings.LoadFrom(path);

        var c64Settings = UserSettings.GetThumbnailWindowSettingsForBoard("C64/250407");
        Assert.NotNull(c64Settings);
        Assert.True(c64Settings!.IsDetached);
        Assert.True(c64Settings.HasWindowLayout);
        Assert.Equal("Maximized", c64Settings.WindowState);
        Assert.Equal(500, c64Settings.WindowWidth);
        Assert.Equal(700, c64Settings.WindowHeight);
        Assert.Equal(60, c64Settings.WindowX);
        Assert.Equal(40, c64Settings.WindowY);

        var plus4Settings = UserSettings.GetThumbnailWindowSettingsForBoard("Plus4/310163");
        Assert.NotNull(plus4Settings);
        Assert.False(plus4Settings!.IsDetached);
        Assert.True(plus4Settings.HasWindowLayout);
        Assert.Equal("Normal", plus4Settings.WindowState);
        Assert.Equal(320, plus4Settings.WindowWidth);

        // A third board, never touched, still starts with nothing saved.
        Assert.Null(UserSettings.GetThumbnailWindowSettingsForBoard("Amstrad/CPC464"));
    }

    [Fact]
    public void Worklog_entry_window_layout_round_trips()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SaveWorklogEntryWindowLayout("Maximized", 1000, 720, 240, 130, 1920, 0, 0.42);
        UserSettings.LoadFrom(path);

        JsonNode json = ReadJson(path);

        Assert.Equal("Maximized", json["worklogEntryWindowState"]!.GetValue<string>());
        Assert.Equal(1000, json["worklogEntryWindowWidth"]!.GetValue<double>());
        Assert.Equal(720, json["worklogEntryWindowHeight"]!.GetValue<double>());
        Assert.Equal(240, json["worklogEntryWindowX"]!.GetValue<int>());
        Assert.Equal(130, json["worklogEntryWindowY"]!.GetValue<int>());
        Assert.Equal(1920, json["worklogEntryWindowScreenX"]!.GetValue<int>());
        Assert.Equal(0, json["worklogEntryWindowScreenY"]!.GetValue<int>());
        Assert.Equal(0.42, json["worklogEntryWindowLeftColumnRatio"]!.GetValue<double>());
        Assert.True(json["hasWorklogEntryWindowLayout"]!.GetValue<bool>());

        // And it reads back through the accessors the window restores from.
        Assert.True(UserSettings.HasWorklogEntryWindowLayout);
        Assert.Equal("Maximized", UserSettings.WorklogEntryWindowState);
        Assert.Equal(1000, UserSettings.WorklogEntryWindowWidth);
        Assert.Equal(720, UserSettings.WorklogEntryWindowHeight);
        Assert.Equal(240, UserSettings.WorklogEntryWindowX);
        Assert.Equal(130, UserSettings.WorklogEntryWindowY);
        Assert.Equal(1920, UserSettings.WorklogEntryWindowScreenX);
        Assert.Equal(0, UserSettings.WorklogEntryWindowScreenY);
        Assert.Equal(0.42, UserSettings.WorklogEntryWindowLeftColumnRatio);
    }

    // THE BUG THIS EXISTS TO CLOSE: a window maximized on a second monitor, without ever being
    // un-maximized there, must still be told to restore onto that monitor - not onto whichever one
    // its last WINDOWED position named, which can be a different one entirely (see
    // WorklogEntryWindowScreenX's own comment). Asserted separately from the round-trip test above
    // so a future change to one cannot silently stop covering the other.
    [Fact]
    public void Worklog_entry_window_screen_position_is_independent_of_the_normal_state_position()
    {
        string path = this.LoadSettings("{}");

        // Last windowed on the primary monitor (0,0), but maximized on a second one to the right.
        UserSettings.SaveWorklogEntryWindowLayout("Maximized", 1000, 720, 50, 50, 1920, 0, 0.5);
        UserSettings.LoadFrom(path);

        Assert.Equal(50, UserSettings.WorklogEntryWindowX);
        Assert.Equal(50, UserSettings.WorklogEntryWindowY);
        Assert.Equal(1920, UserSettings.WorklogEntryWindowScreenX);
        Assert.Equal(0, UserSettings.WorklogEntryWindowScreenY);
    }

    // The flag is what tells the window whether to apply a saved position at all. Without a saved
    // layout the window must keep WindowStartupLocation="CenterOwner" rather than jumping to (0,0),
    // so a fresh settings file has to report false.
    [Fact]
    public void A_fresh_settings_file_has_no_worklog_entry_window_layout()
    {
        this.LoadSettings("{}");

        Assert.False(UserSettings.HasWorklogEntryWindowLayout);
    }

    // Defaults match the window's own declared size, so a first run and a settings file that
    // predates this feature both open at the size the XAML asks for.
    [Fact]
    public void The_default_worklog_entry_window_size_matches_the_windows_declared_size()
    {
        this.LoadSettings("{}");

        Assert.Equal(1200, UserSettings.WorklogEntryWindowWidth);
        Assert.Equal(800, UserSettings.WorklogEntryWindowHeight);
        Assert.Equal("Normal", UserSettings.WorklogEntryWindowState);

        // 0.6 is the 3*:2* split the XAML declares, so an unsaved window opens exactly as designed.
        Assert.Equal(0.6, UserSettings.WorklogEntryWindowLeftColumnRatio);
    }

    // A settings file written by an older build has none of these keys; reading it must not throw
    // and must fall back to the defaults rather than a zero-sized window.
    [Fact]
    public void A_settings_file_without_the_worklog_keys_falls_back_to_defaults()
    {
        this.LoadSettings("""{ "region": "NTSC" }""");

        Assert.False(UserSettings.HasWorklogEntryWindowLayout);
        Assert.Equal(1200, UserSettings.WorklogEntryWindowWidth);
        Assert.Equal(800, UserSettings.WorklogEntryWindowHeight);
        Assert.Equal(0.6, UserSettings.WorklogEntryWindowLeftColumnRatio);
    }

    // ###########################################################################################
    // The name and contact a user is credited by (2026-10-26) - remembered together, written to the
    // file, read back; a blank name changes nothing, since nobody is credited by nothing. Never the
    // contact email: credits are shown to everybody.
    // ###########################################################################################
    [Fact]
    public void The_credit_name_and_contact_are_remembered_together_and_a_blank_name_changes_nothing()
    {
        string path = this.LoadSettings("""{ "contactEmail": "me@example.org" }""");

        Assert.Equal(string.Empty, UserSettings.CreditName);
        Assert.Equal(string.Empty, UserSettings.CreditContact);

        UserSettings.RememberCreditIdentity(" Anna ", " RHD ");
        UserSettings.RememberCreditIdentity("  ", "lost");

        Assert.Equal(("Anna", "RHD"), (UserSettings.CreditName, UserSettings.CreditContact));
        Assert.Equal("Anna", ReadJson(path)["creditName"]!.GetValue<string>());
        Assert.Equal("RHD", ReadJson(path)["creditContact"]!.GetValue<string>());

        UserSettings.LoadFrom(path);
        Assert.Equal(("Anna", "RHD"), (UserSettings.CreditName, UserSettings.CreditContact));
        Assert.Equal("me@example.org", UserSettings.ContactEmail);
    }

    // ###########################################################################################
    // The Contribute tab's dragged widths (owner request, 2026-10-29) - per board, a board never
    // dragged on taking the width dragged last, and both kept in the file across a restart.
    // ###########################################################################################
    [Fact]
    public void The_contribute_tabs_widths_are_kept_per_board_and_survive_a_restart()
    {
        string path = this.LoadSettings("{}");

        Assert.Equal(ContributeWidths.DefaultNavWidth, UserSettings.ContributeNavWidthFor("Commodore 64|250407"));
        Assert.Equal(ContributeWidths.DefaultPreviewWidth, UserSettings.ContributeImagePreviewWidthFor("Commodore 64|250407"));

        UserSettings.RememberContributeNavWidth("Commodore 64|250407", 330);
        UserSettings.RememberContributeImagePreviewWidth("Commodore 64|250407", 480);
        UserSettings.RememberContributeNavWidth("Commodore 128|310378", 290);

        UserSettings.LoadFrom(path);

        Assert.Equal(330, UserSettings.ContributeNavWidthFor("Commodore 64|250407"));
        Assert.Equal(290, UserSettings.ContributeNavWidthFor("Commodore 128|310378"));
        Assert.Equal(290, UserSettings.ContributeNavWidthFor("Commodore VIC-20|250403"));
        Assert.Equal(480, UserSettings.ContributeImagePreviewWidthFor("Commodore VIC-20|250403"));
        Assert.Equal(330, ReadJson(path)["contributeNavWidthByBoard"]!["Commodore 64|250407"]!.GetValue<double>());
    }

    // ###########################################################################################
    // A settings file whose per-board widths are null - written by hand, or damaged - reads as none
    // (code review, 2026-10-30): the Contribute tab asked for a width from every board shown and threw.
    // ###########################################################################################
    [Fact]
    public void A_settings_file_with_no_per_board_widths_reads_as_none()
    {
        this.LoadSettings("""{ "contributeNavWidth": 300, "contributeNavWidthByBoard": null, "contributeImagePreviewWidthByBoard": null }""");

        Assert.Equal(300, UserSettings.ContributeNavWidthFor("Commodore 64|250407"));
        Assert.Equal(ContributeWidths.DefaultPreviewWidth, UserSettings.ContributeImagePreviewWidthFor("Commodore 64|250407"));

        UserSettings.RememberContributeNavWidth("Commodore 64|250407", 330);
        UserSettings.RememberContributeImagePreviewWidth("Commodore 64|250407", 480);

        Assert.Equal(330, UserSettings.ContributeNavWidthFor("Commodore 64|250407"));
        Assert.Equal(480, UserSettings.ContributeImagePreviewWidthFor("Commodore 64|250407"));
    }

    // ###########################################################################################
    // The introduction tours (owner request, 2026-11-11; Main.Tours.cs): each tab's tour as last seen, kept by the tab's
    // name - none for a tab never shown one, and "Take the introduction tours again" forgets them all.
    // ###########################################################################################
    [Fact]
    public void Each_tabs_introduction_tour_is_remembered_by_its_version_until_forgotten()
    {
        string path = this.LoadSettings("{}");

        Assert.Null(UserSettings.IntroductionTourSeen("Schematics"));

        UserSettings.SetIntroductionTourSeen("Schematics", "4.0.0");
        UserSettings.SetIntroductionTourSeen("Contribute", "4.1.0");
        UserSettings.LoadFrom(path);

        Assert.Equal("4.0.0", UserSettings.IntroductionTourSeen("Schematics"));
        Assert.Equal("4.1.0", UserSettings.IntroductionTourSeen("Contribute"));
        Assert.Null(UserSettings.IntroductionTourSeen("Workbooks"));
        Assert.Equal("4.0.0", ReadJson(path)["introductionToursSeen"]!["Schematics"]!.GetValue<string>());

        UserSettings.ForgetIntroductionToursSeen();
        UserSettings.LoadFrom(path);

        Assert.Null(UserSettings.IntroductionTourSeen("Schematics"));
        Assert.Null(UserSettings.IntroductionTourSeen("Contribute"));
    }

    // A settings file written by hand, or by a CRT before the tours, with null where the tours are: none seen.
    [Fact]
    public void A_settings_file_with_no_tours_reads_as_none_seen()
    {
        this.LoadSettings("""{ "introductionToursSeen": null, "introductionTourStepsLeftOut": null }""");

        Assert.Null(UserSettings.IntroductionTourSeen("Schematics"));
        Assert.Empty(UserSettings.IntroductionTourStepsLeftOut("Schematics"));

        UserSettings.SetIntroductionTourSeen("Schematics", "4.0.0");

        Assert.Equal("4.0.0", UserSettings.IntroductionTourSeen("Schematics"));
    }

    // ###########################################################################################
    // The steps a tour left out, as what they are about was not on screen (code review, 2026-11-12): kept with the version
    // seen, replaced by the next tour's, left as they are when none is handed in, and forgotten with the tours.
    // ###########################################################################################
    [Fact]
    public void The_steps_a_tour_left_out_are_kept_with_it_until_forgotten()
    {
        string path = this.LoadSettings("{}");

        UserSettings.SetIntroductionTourSeen("Workbooks", "4.0.0", ["Your repairs", "The repair, step by step"]);
        UserSettings.LoadFrom(path);

        Assert.Equal(["Your repairs", "The repair, step by step"], UserSettings.IntroductionTourStepsLeftOut("Workbooks"));
        Assert.Empty(UserSettings.IntroductionTourStepsLeftOut("Schematics"));
        Assert.Equal("Your repairs", ReadJson(path)["introductionTourStepsLeftOut"]!["Workbooks"]![0]!.GetValue<string>());

        // Handed none, they stay; handed a list, it replaces them; handed an empty one, the tab leaves nothing out.
        UserSettings.SetIntroductionTourSeen("Workbooks", "4.1.0");
        Assert.Equal(["Your repairs", "The repair, step by step"], UserSettings.IntroductionTourStepsLeftOut("Workbooks"));

        UserSettings.SetIntroductionTourSeen("Workbooks", "4.1.0", ["Your repairs"]);
        Assert.Equal(["Your repairs"], UserSettings.IntroductionTourStepsLeftOut("Workbooks"));

        UserSettings.SetIntroductionTourSeen("Workbooks", "4.1.0", []);
        UserSettings.LoadFrom(path);
        Assert.Empty(UserSettings.IntroductionTourStepsLeftOut("Workbooks"));
        Assert.Equal("4.1.0", UserSettings.IntroductionTourSeen("Workbooks"));

        UserSettings.SetIntroductionTourSeen("Contribute", "4.0.0", ["Pick a component"]);
        UserSettings.ForgetIntroductionToursSeen();
        UserSettings.LoadFrom(path);

        Assert.Empty(UserSettings.IntroductionTourStepsLeftOut("Contribute"));
        Assert.Null(UserSettings.IntroductionTourSeen("Contribute"));
    }

    // ###########################################################################################
    // "Test deep capture" passed on a model is kept by its name, capitals aside (2026-12-05): written to the file, read back, taken
    // along by a rename - and nothing for a model never tested.
    // ###########################################################################################
    [Fact]
    public void A_deep_capture_test_passed_is_kept_by_the_model_s_name_and_follows_a_rename()
    {
        string path = this.LoadSettings("{}");
        var pass = new Handlers.Oscilloscope.DeepCaptureTestPass("ab12", 14, 198_400, "2026-12-05T10:00:00Z");

        Assert.Null(UserSettings.DeepCaptureTestPassed("Rigol", "DS2202A"));
        UserSettings.SetDeepCaptureTestPassed(" Rigol ", "DS2202A", pass);
        UserSettings.Flush();

        JsonNode kept = ReadJson(path)["deepCaptureTestsPassed"]!["rigol\nds2202a"]!;
        Assert.Equal((14, 198_400d), ((int)kept["screenDivisions"]!, (double)kept["readBytesPerSecond"]!));

        UserSettings.LoadFrom(path);
        Assert.Equal(pass, UserSettings.DeepCaptureTestPassed("RIGOL", "ds2202a"));

        UserSettings.MoveDeepCaptureTestPassed("Rigol", "DS2202A", "Rigol", "DS2202A mine");
        Assert.Null(UserSettings.DeepCaptureTestPassed("Rigol", "DS2202A"));
        Assert.Equal(pass, UserSettings.DeepCaptureTestPassed("Rigol", "DS2202A mine"));
    }
}
