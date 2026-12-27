using CRT;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using System.Threading.Tasks;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // Persisted user preferences model. Defaults to enabled for all online features.
    // ###########################################################################################
    internal sealed class UserSettingsData
    {
        [JsonPropertyName("checkVersionOnLaunch")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? CheckVersionOnLaunch { get; set; }

        [JsonPropertyName("checkDataOnLaunch")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? CheckDataOnLaunch { get; set; }

        // Whether CRT sends usage statistics - the daily check-in and the board views (owner request, 2026-12-12: an opt-out, "like I
        // need to do for the iPhone app"). On until unchecked; null in a file from before it reads as on.
        [JsonPropertyName(UserSettingsData.SendUsageStatisticsName)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? SendUsageStatistics { get; set; }

        // The day of the last check-in the service answered - at launch, or on a later day CRT stayed open - as the server counts it
        // (Danish time), "2026-12-12" - so CRT checks in at most once a day (owner decision, 2026-12-12: option C, no address stored,
        // so a check-in a day stands for an installation in use that day).
        [JsonPropertyName(UserSettingsData.LastCheckInDayName)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? LastCheckInDay { get; set; }

        // The day number the daily check-in sends on CheckInDayNumberDay (CRT.Data's CheckInContract.DayNumberField) - kept so a
        // check-in sent again that day, its answer lost, is the same installation to the service; a new one each day, and none
        // kept once the service answered (NoteCheckedIn) or usage statistics are unchecked.
        [JsonPropertyName(UserSettingsData.CheckInDayNumberName)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? CheckInDayNumber { get; set; }

        [JsonPropertyName(UserSettingsData.CheckInDayNumberDayName)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? CheckInDayNumberDay { get; set; }

        // The same three for the test instance, which an alpha or a beta checks in to (owner decision, 2026-12-14) - kept apart
        // from a release's, as the two count in two databases: one set for both, a pre-release's check-in of the day stopped the
        // release's, and the release's the pre-release's (UserSettings.CheckInsGoToTestServer).
        [JsonPropertyName(UserSettingsData.LastCheckInDayName + UserSettingsData.TestServiceSuffix)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? LastCheckInDayTest { get; set; }

        [JsonPropertyName(UserSettingsData.CheckInDayNumberName + UserSettingsData.TestServiceSuffix)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? CheckInDayNumberTest { get; set; }

        [JsonPropertyName(UserSettingsData.CheckInDayNumberDayName + UserSettingsData.TestServiceSuffix)]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? CheckInDayNumberDayTest { get; set; }

        // The check-in's names in the settings file, spelt once - UserSettings.WithOtherServicesCheckIn reads them as text.
        internal const string SendUsageStatisticsName = "sendUsageStatistics";
        internal const string LastCheckInDayName = "lastCheckInDay";
        internal const string CheckInDayNumberName = "checkInDayNumber";
        internal const string CheckInDayNumberDayName = "checkInDayNumberDay";
        internal const string TestServiceSuffix = "Test";

        [JsonPropertyName("showDevelopmentVersionNotification")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ShowDevelopmentVersionNotification { get; set; }

        [JsonPropertyName("allowAlphaVersionNotification")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? AllowAlphaVersionNotification { get; set; }

        [JsonPropertyName("validateDataOnLaunch")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ValidateDataOnLaunch { get; set; }

        [JsonPropertyName("debugLogging")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DebugLogging { get; set; }

        [JsonPropertyName("multipleInstancesForComponentPopup")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? MultipleInstancesForComponentPopup { get; set; }

        // The pinout in a window of its own beside the component popup (owner request, 2026-11-07), and that window's
        // place - one for every popup, board and component. Its size is no setting: it fits what it shows (owner request,
        // 2026-11-17); the "pinoutWindowWidth" and "pinoutWindowHeight" pre-releases wrote are dropped at the next save.
        [JsonPropertyName("detachPinoutInComponentPopup")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DetachPinoutInComponentPopup { get; set; }

        [JsonPropertyName("hasPinoutWindowLayout")] public bool HasPinoutWindowPlace { get; set; } = false;
        [JsonPropertyName("pinoutWindowX")] public int PinoutWindowX { get; set; } = 0;
        [JsonPropertyName("pinoutWindowY")] public int PinoutWindowY { get; set; } = 0;

        // The time of the last fatal crash report the "CRT closed unexpectedly" card has said (CrashReports), as the crash
        // file writes it - so each is said once.
        [JsonPropertyName("lastCrashReportSaid")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? LastCrashReportSaid { get; set; }

        [JsonPropertyName("detachSchematicsThumbnails")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DetachSchematicsThumbnails { get; set; }

        [JsonPropertyName("enableNetworkConnectedOscilloscopeTab")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? EnableNetworkConnectedOscilloscopeTab { get; set; }

        [JsonPropertyName("enableMiniproExperimentalMode")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? EnableMiniproExperimentalMode { get; set; }

        [JsonPropertyName("enableMiniproExperimentalDemoMode")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? EnableMiniproExperimentalDemoMode { get; set; }

        [JsonPropertyName("enableWorklog")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? EnableWorklog { get; set; }

        // "View as officially published" (NewContributeStrategy.md Phase 2, session 2b) - hides
        // every local draft's edits so a contributor can always see what everyone else sees.
        [JsonPropertyName("viewOfficialPublishedOnly")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ViewOfficialPublishedOnly { get; set; }

        // The Maintainer tab (2026-09-29, the maintainer application merged into CRT): whether it is
        // shown, and its table's "Show changes only".
        [JsonPropertyName("enableMaintainerTab")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? EnableMaintainerTab { get; set; }

        // "Show changes only" until 2026-10-02 - read once, as MaintainerTableFilter's starting
        // value, and cleared when that is first written.
        [JsonPropertyName("maintainerShowChangesOnly")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? MaintainerShowChangesOnly { get; set; }

        // The table's colour-key pills picked as its filter - BoardTableRowFilter.Format.
        [JsonPropertyName("maintainerTableFilter")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? MaintainerTableFilter { get; set; }

        // The Boards screen's "Compare sources" (2026-10-09).
        [JsonPropertyName("maintainerCompareSources")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? MaintainerCompareSources { get; set; }

        // Whether the Maintainer tab hides itself when nothing is waiting (2026-10-01).
        [JsonPropertyName("showMaintainerTabOnlyWhenWorkWaiting")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ShowMaintainerTabOnlyWhenWorkWaiting { get; set; }

        [JsonPropertyName("maintainerLastSubmissionId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public long? MaintainerLastSubmissionId { get; set; }

        [JsonPropertyName("maintainerLastBetaSystemId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? MaintainerLastBetaBoardId { get; set; }

        [JsonPropertyName("maintainerLastSystemId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? MaintainerLastBoardId { get; set; }

        [JsonPropertyName("workbooksScope")] public string WorkbooksScope { get; set; } = "CurrentBoard";

        [JsonPropertyName("deviceSorting")] public string DeviceSorting { get; set; } = OwnedDeviceSorting.ByName;

        [JsonPropertyName("worklogCurrencyCode")] public string WorklogCurrencyCode { get; set; } = WorklogCurrency.DefaultCode;

        [JsonPropertyName("worklogCommentsSortNewestFirst")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? WorklogCommentsSortNewestFirst { get; set; }

        [JsonPropertyName("worklogWorkDoneSortNewestFirst")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? WorklogWorkDoneSortNewestFirst { get; set; }

        [JsonPropertyName("worklogShowEntriesChecked")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? WorklogShowEntriesChecked { get; set; }

        // The worklog bar's device filter - null: "Show workbooks for all devices" (2026-11-06).
        [JsonPropertyName("worklogBarDeviceId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? WorklogBarDeviceId { get; set; }

        // "Write a detailed log" since contributor mode went (slice 6) - the stored name stays.
        [JsonPropertyName("contributorMode")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ContributorMode { get; set; }

        [JsonPropertyName("leftPanelWidth")] public double LeftPanelWidth { get; set; } = 200.0;
        [JsonPropertyName("workbooksLeftPanelWidth")] public double WorkbooksLeftPanelWidth { get; set; } = 200.0;
        [JsonPropertyName("workbooksEntryListWidth")] public double WorkbooksEntryListWidth { get; set; } = 347.0;
        [JsonPropertyName("configurationCataloguePanelWidth")] public double ConfigurationCataloguePanelWidth { get; set; } = 320.0;

        // The Contribute tab's two dragged widths (owner request, 2026-10-29): its left column, and
        // the preview on a schematic image's card - per board, and the one dragged last for a board
        // never dragged on (ContributeWidthFor).
        [JsonPropertyName("contributeNavWidth")] public double ContributeNavWidth { get; set; } = ContributeWidths.DefaultNavWidth;
        [JsonPropertyName("contributeNavWidthByBoard")] public Dictionary<string, double> ContributeNavWidthByBoard { get; set; } = new();
        [JsonPropertyName("contributeImagePreviewWidth")] public double ContributeImagePreviewWidth { get; set; } = ContributeWidths.DefaultPreviewWidth;
        [JsonPropertyName("contributeImagePreviewWidthByBoard")] public Dictionary<string, double> ContributeImagePreviewWidthByBoard { get; set; } = new();

        // Whether a KiCad import on the Contribute tab adds the KiCad board's components to the board
        // too (owner request, 2026-11-01: "it should add all components when importing the KiCad data
        // ... Have checkbox if it should add all data automatically also?") - "KiCad data"'s check box,
        // ticked until it is unticked.
        [JsonPropertyName("kiCadImportAddsComponents")] public bool KiCadImportAddsComponents { get; set; } = true;

        // Hardware/board/schematic keys the user has UNCHECKED in the Configuration tab's
        // visibility tree - see CatalogueVisibility. Unlisted keys default to checked/visible, so
        // newly synced hardware, boards and schematics show up with no migration needed.
        //
        // Case-insensitive, like every other hardware/board/schematic name comparison in the app.
        // System.Text.Json REPLACES the set on deserialization rather than filling this one, which
        // drops the comparer - NormalizeCatalogueKeySets re-applies it after every load.
        [JsonPropertyName("catalogueUncheckedKeys")] public HashSet<string> CatalogueUncheckedKeys { get; set; } =
            new(StringComparer.OrdinalIgnoreCase);

        // Hardware/board keys the user has COLLAPSED in the same tree - only hardware and board
        // rows can collapse (a schematic row has no children). Unlisted keys default to expanded,
        // matching the tree's "fully expanded by default" starting state. Same comparer, same
        // deserialization caveat as above.
        [JsonPropertyName("catalogueCollapsedKeys")] public HashSet<string> CatalogueCollapsedKeys { get; set; } =
            new(StringComparer.OrdinalIgnoreCase);

        // Whether the Workbooks tab's workbook-summary strip is expanded to its full breakdown.
        // Collapsed by default: the one-line headline is always visible either way, and starting
        // expanded would push the board pane down for every user to show detail most do not need
        // on every visit.
        [JsonPropertyName("workbooksSummaryExpanded")] public bool WorkbooksSummaryExpanded { get; set; }
        [JsonPropertyName("schematicsSplitterRatios")] public Dictionary<string, double> SchematicsSplitterRatios { get; set; } = new();
        [JsonPropertyName("selectedCategoriesByBoard")] public Dictionary<string, List<string>> SelectedCategoriesByBoard { get; set; } = new();
        [JsonPropertyName("seenCategoriesByBoard")] public Dictionary<string, List<string>> SeenCategoriesByBoard { get; set; } = new();
        [JsonPropertyName("activeWorkbookIdByBoard")] public Dictionary<string, int> ActiveWorkbookIdByBoard { get; set; } = new();
        [JsonPropertyName("lastHardware")] public string LastHardware { get; set; } = string.Empty;
        [JsonPropertyName("lastBoardByHardware")] public Dictionary<string, string> LastBoardByHardware { get; set; } = new();
        [JsonPropertyName("lastSchematicByBoard")] public Dictionary<string, string> LastSchematicByBoard { get; set; } = new();
        [JsonPropertyName("region")] public string Region { get; set; } = "PAL";

        // A region of a board's own picked on that board (2026-11-09) - "region" stays PAL or NTSC, as CRT 3.x reads it.
        [JsonPropertyName("regionByBoard")] public Dictionary<string, string> RegionByBoard { get; set; } = new();
        [JsonPropertyName("collectionByBoard")] public Dictionary<string, string> CollectionByBoard { get; set; } = new();

        // The format "Copy link" writes a collection's link in, by name (CollectionLinkFormats; owner decision, 2026-11-28).
        [JsonPropertyName("collectionLinkFormat")] public string CollectionLinkFormat { get; set; } = "BbCode";

        // Whether a capture into a collection is the oscilloscope's memory, not its screen (owner request, 2026-12-03).
        [JsonPropertyName("collectionDeepCapture")] public bool CollectionDeepCapture { get; set; } = false;

        // Whether a round of "Capture from oscilloscope pin-by-pin" says the pins out loud, not the long beep (owner request, 2026-12-08).
        [JsonPropertyName("captureSaysPins")] public bool CaptureSaysPins { get; set; } = true;
        [JsonPropertyName("theme")] public string ThemeVariant { get; set; } = "Light";
        [JsonPropertyName("hasWindowPlacement")] public bool HasWindowPlacement { get; set; } = false;
        [JsonPropertyName("windowState")] public string WindowState { get; set; } = "Normal";
        [JsonPropertyName("windowWidth")] public double WindowWidth { get; set; } = 1024.0;
        [JsonPropertyName("windowHeight")] public double WindowHeight { get; set; } = 768.0;
        [JsonPropertyName("windowX")] public int WindowX { get; set; } = 0;
        [JsonPropertyName("windowY")] public int WindowY { get; set; } = 0;
        [JsonPropertyName("windowScreenX")] public int WindowScreenX { get; set; } = 0;
        [JsonPropertyName("windowScreenY")] public int WindowScreenY { get; set; } = 0;
        [JsonPropertyName("windowScreenWidth")] public int WindowScreenWidth { get; set; } = 1920;
        [JsonPropertyName("windowScreenHeight")] public int WindowScreenHeight { get; set; } = 1080;
        [JsonPropertyName("windowScreenScaling")] public double WindowScreenScaling { get; set; } = 1.0;
        [JsonPropertyName("hasComponentInfoWindowLayout")] public bool HasComponentInfoWindowLayout { get; set; } = false;
        [JsonPropertyName("componentInfoWindowState")] public string ComponentInfoWindowState { get; set; } = "Normal";
        [JsonPropertyName("componentInfoWindowWidth")] public double ComponentInfoWindowWidth { get; set; } = 680.0;
        [JsonPropertyName("componentInfoWindowHeight")] public double ComponentInfoWindowHeight { get; set; } = 420.0;
        [JsonPropertyName("componentInfoWindowLeftColumnRatio")] public double ComponentInfoWindowLeftColumnRatio { get; set; } = 0.5;
        [JsonPropertyName("componentInfoWindowThumbnailRowHeight")] public double ComponentInfoWindowThumbnailRowHeight { get; set; } = 100.0;
        [JsonPropertyName("componentInfoWindowX")] public int ComponentInfoWindowX { get; set; } = 0;
        [JsonPropertyName("componentInfoWindowY")] public int ComponentInfoWindowY { get; set; } = 0;
        // "Capture from oscilloscope pin-by-pin"'s window, one place for all (owner request, 2026-11-20: "remember size and position").
        [JsonPropertyName("hasBaselineCaptureWindowLayout")] public bool HasBaselineCaptureWindowLayout { get; set; } = false;
        [JsonPropertyName("baselineCaptureWindowState")] public string BaselineCaptureWindowState { get; set; } = "Normal";
        [JsonPropertyName("baselineCaptureWindowWidth")] public double BaselineCaptureWindowWidth { get; set; } = 1280.0;
        [JsonPropertyName("baselineCaptureWindowHeight")] public double BaselineCaptureWindowHeight { get; set; } = 820.0;
        [JsonPropertyName("baselineCaptureWindowX")] public int BaselineCaptureWindowX { get; set; } = 0;
        [JsonPropertyName("baselineCaptureWindowY")] public int BaselineCaptureWindowY { get; set; } = 0;
        // Its automatic run's own window (owner request, 2026-12-02).
        [JsonPropertyName("hasBaselineRunWindowLayout")] public bool HasBaselineRunWindowLayout { get; set; } = false;
        [JsonPropertyName("baselineRunWindowState")] public string BaselineRunWindowState { get; set; } = "Normal";
        [JsonPropertyName("baselineRunWindowWidth")] public double BaselineRunWindowWidth { get; set; } = 1440.0;
        [JsonPropertyName("baselineRunWindowHeight")] public double BaselineRunWindowHeight { get; set; } = 900.0;
        [JsonPropertyName("baselineRunWindowX")] public int BaselineRunWindowX { get; set; } = 0;
        [JsonPropertyName("baselineRunWindowY")] public int BaselineRunWindowY { get; set; } = 0;
        [JsonPropertyName("hasCollectionReplayWindowLayout")] public bool HasCollectionReplayWindowLayout { get; set; } = false;
        [JsonPropertyName("collectionReplayWindowState")] public string CollectionReplayWindowState { get; set; } = "Normal";
        [JsonPropertyName("collectionReplayWindowWidth")] public double CollectionReplayWindowWidth { get; set; } = 1200.0;
        [JsonPropertyName("collectionReplayWindowHeight")] public double CollectionReplayWindowHeight { get; set; } = 800.0;
        [JsonPropertyName("collectionReplayWindowX")] public int CollectionReplayWindowX { get; set; } = 0;
        [JsonPropertyName("collectionReplayWindowY")] public int CollectionReplayWindowY { get; set; } = 0;
        // A collection's window, one place for all (owner request, 2026-11-28: "do save its size and position, so it will open same
        // size and place the next time the user opens it").
        [JsonPropertyName("hasCollectionWindowLayout")] public bool HasCollectionWindowLayout { get; set; } = false;
        [JsonPropertyName("collectionWindowState")] public string CollectionWindowState { get; set; } = "Normal";
        [JsonPropertyName("collectionWindowWidth")] public double CollectionWindowWidth { get; set; } = 980.0;
        [JsonPropertyName("collectionWindowHeight")] public double CollectionWindowHeight { get; set; } = 720.0;
        [JsonPropertyName("collectionWindowX")] public int CollectionWindowX { get; set; } = 0;
        [JsonPropertyName("collectionWindowY")] public int CollectionWindowY { get; set; } = 0;
        [JsonPropertyName("hasWorklogEntryWindowLayout")] public bool HasWorklogEntryWindowLayout { get; set; } = false;
        [JsonPropertyName("worklogEntryWindowState")] public string WorklogEntryWindowState { get; set; } = "Normal";
        [JsonPropertyName("worklogEntryWindowWidth")] public double WorklogEntryWindowWidth { get; set; } = 1200.0;
        [JsonPropertyName("worklogEntryWindowHeight")] public double WorklogEntryWindowHeight { get; set; } = 800.0;
        [JsonPropertyName("worklogEntryWindowX")] public int WorklogEntryWindowX { get; set; } = 0;
        [JsonPropertyName("worklogEntryWindowY")] public int WorklogEntryWindowY { get; set; } = 0;

        // The top-left of the SCREEN the window was last on, independent of WorklogEntryWindowX/Y
        // (the Normal-state restore position). Needed only for the Maximized case: restoring a
        // maximized window by setting WindowState alone maximizes it on whatever monitor the OS
        // last remembers, which is wrong once the window was dragged to - and maximized on -
        // another monitor without ever being un-maximized there (WorklogEntryWindowX/Y then never
        // updates, since position is only tracked in Normal state). Restoring instead moves the
        // window onto this screen first, then maximizes - the same two-step Main.axaml.cs's own
        // window placement uses for the same reason.
        [JsonPropertyName("worklogEntryWindowScreenX")] public int WorklogEntryWindowScreenX { get; set; } = 0;
        [JsonPropertyName("worklogEntryWindowScreenY")] public int WorklogEntryWindowScreenY { get; set; } = 0;

        [JsonPropertyName("worklogEntryWindowLeftColumnRatio")] public double WorklogEntryWindowLeftColumnRatio { get; set; } = 0.6;

        [JsonPropertyName("hasSchematicsThumbnailsWindowLayout")] public bool HasSchematicsThumbnailsWindowLayout { get; set; } = false;
        [JsonPropertyName("schematicsThumbnailsWindowState")] public string SchematicsThumbnailsWindowState { get; set; } = "Normal";
        [JsonPropertyName("schematicsThumbnailsWindowWidth")] public double SchematicsThumbnailsWindowWidth { get; set; } = 420.0;
        [JsonPropertyName("schematicsThumbnailsWindowHeight")] public double SchematicsThumbnailsWindowHeight { get; set; } = 600.0;
        [JsonPropertyName("schematicsThumbnailsWindowX")] public int SchematicsThumbnailsWindowX { get; set; } = 0;
        [JsonPropertyName("schematicsThumbnailsWindowY")] public int SchematicsThumbnailsWindowY { get; set; } = 0;

        // Whether "Detach thumbnails into their own window" and the detached window's own size/state/
        // position are remembered PER BOARD rather than as the single set above. Only meaningful
        // while DetachSchematicsThumbnails-the-checkbox has ever been usable - see
        // TabConfiguration's RememberThumbnailWindowSettingsPerBoardCheckBox, enabled only while
        // that checkbox is ticked.
        [JsonPropertyName("rememberThumbnailWindowSettingsPerBoard")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? RememberThumbnailWindowSettingsPerBoard { get; set; }

        [JsonPropertyName("thumbnailWindowSettingsByBoard")] public Dictionary<string, ThumbnailWindowBoardSettings> ThumbnailWindowSettingsByBoard { get; set; } = new();
        [JsonPropertyName("componentInfoScrollAction")] public string ComponentInfoScrollAction { get; set; } = "Image change";
        [JsonPropertyName("schematicsLabelBoard")] public bool SchematicsLabelBoard { get; set; } = false;
        [JsonPropertyName("schematicsLabelTechnical")] public bool SchematicsLabelTechnical { get; set; } = false;
        [JsonPropertyName("schematicsLabelFriendly")] public bool SchematicsLabelFriendly { get; set; } = false;
        [JsonPropertyName("schematicsLabelSelectedOnly")] public bool SchematicsLabelSelectedOnly { get; set; } = false;
        [JsonPropertyName("schematicsLabelsPanelExpanded")] public bool SchematicsLabelsPanelExpanded { get; set; } = true;
        [JsonPropertyName("schematicsBoardSettingsPanelExpanded")] public bool SchematicsBoardSettingsPanelExpanded { get; set; } = true;
        [JsonPropertyName("schematicsGlobalSettingsPanelExpanded")] public bool SchematicsGlobalSettingsPanelExpanded { get; set; } = true;
        // The Schematics view's one-time tip on moving and zooming the picture, seen and put away
        // (CRT 4.0 step 5).
        [JsonPropertyName("schematicsPanHintSeen")] public bool SchematicsPanHintSeen { get; set; }

        // Each tab's introduction tour as last seen here - by the tab's name ("Schematics"), the newest version of a step of
        // the tour then (TourPlan.VersionToRemember; owner request, 2026-11-11, Main.Tours.cs). A tab not here has never
        // shown its tour; one at an older version shows what came since.
        [JsonPropertyName("introductionToursSeen")] public Dictionary<string, string> IntroductionToursSeen { get; set; } = new();

        // The steps of each tab's tour its last showing left out, or said only in part, as what they are about was not on
        // screen then - by the tab's name, each step by its headline (TourPlan.LeftOutBefore; code review, 2026-11-12). A
        // tab not here left nothing out.
        [JsonPropertyName("introductionTourStepsLeftOut")] public Dictionary<string, List<string>> IntroductionTourStepsLeftOut { get; set; } = new();

        // When each of the user's own oscilloscope models was last sent in (CRT 4.0 step 5, "Submit
        // this model"), by "<vendor>\n<series or model>" lower-cased - the date as yyyy-MM-dd. Only
        // shown in the model editor; the outcome comes by mail.
        [JsonPropertyName("oscilloscopeModelsSent")] public Dictionary<string, string> OscilloscopeModelsSent { get; set; } = new();

        // "Test deep capture" passed on each oscilloscope model, by "<vendor>\n<series or model>" lower-cased - what it measured and
        // the model's values as tested (Handlers.Oscilloscope.DeepCaptureTestPass; owner request, 2026-12-05: "mandatory to pass,
        // before "Deep capture" can be run"). A model not here has never passed it on this computer.
        [JsonPropertyName("deepCaptureTestsPassed")] public Dictionary<string, Handlers.Oscilloscope.DeepCaptureTestPass> DeepCaptureTestsPassed { get; set; } = new();
        [JsonPropertyName("schematicsNetConnectionsPanelExpanded")] public bool SchematicsNetConnectionsPanelExpanded { get; set; } = true;
        [JsonPropertyName("schematicsShowTracesOnComponentSelect")] public bool SchematicsShowTracesOnComponentSelect { get; set; } = true;
        [JsonPropertyName("blinkSelected")] public bool BlinkSelected { get; set; } = false;
        [JsonPropertyName("schematicsOrderByBoard")] public Dictionary<string, List<string>> SchematicsOrderByBoard { get; set; } = new();

        // Each board's schematic images as CRT last showed them - name and image file (2026-10-10).
        // The next time the board is shown, the user's own worklogs and settings that name an image
        // follow its FILE to whatever it is called now (LocalSchematicRename.CatchUp).
        [JsonPropertyName("schematicImagesByBoard")] public Dictionary<string, List<SchematicImageSetting>> SchematicImagesByBoard { get; set; } = new();
        [JsonPropertyName("contactEmail")] public string ContactEmail { get; set; } = string.Empty;

        // The name or handle - and the contact, if any - this user wants in a board's credits (CRT 4.0,
        // 2026-10-26, owner decision: "Yes, let us try that"). Remembered the first time they credit
        // themselves; never the contact email above, since credits are shown to everybody.
        [JsonPropertyName("creditName")] public string CreditName { get; set; } = string.Empty;
        [JsonPropertyName("creditContact")] public string CreditContact { get; set; } = string.Empty;

        [JsonPropertyName("oscilloscopeVendor")] public string LastOscilloscopeVendor { get; set; } = string.Empty;
        [JsonPropertyName("oscilloscopeSeriesByVendor")] public Dictionary<string, string> LastOscilloscopeSeriesByVendor { get; set; } = new();
        [JsonPropertyName("oscilloscopeHost")] public string OscilloscopeHost { get; set; } = "192.168.0.100";
        [JsonPropertyName("oscilloscopePort")] public int OscilloscopePort { get; set; } = 5025;
        [JsonPropertyName("oscilloscopeAutoConnect")] public bool OscilloscopeAutoConnect { get; set; } = false;
        // "Numpad controls oscilloscope" in the component info window - gone from CRT on 2026-12-06 (owner request: only the virtual
        // oscilloscope sets the oscilloscope), but the stored name stays and is written as found: CRT 3.x reads the same file and goes by it.
        [JsonPropertyName("componentInfoKeyboardHandling")] public string ComponentInfoKeyboardHandling { get; set; } = "Control oscilloscope";
        [JsonPropertyName("oscilloscopeImageFolder")] public string OscilloscopeImageFolder { get; set; } = string.Empty;
        [JsonPropertyName("oscilloscopeSyncEnabled")] public bool? ComponentInfoOscilloscopeSyncEnabled { get; set; }
        [JsonPropertyName("interactiveCadTraceHoverMode")] public string InteractiveCadTraceHoverMode { get; set; } = "Always";
        // "Mark first pin on component" per board - gone from CRT on 2026-11-17 (owner decision: pin 1 is always marked), but
        // the stored name stays and is written as found: CRT 3.x reads the same file and goes by it.
        [JsonPropertyName("schematicsMarkPin1OnSelectedComponentByBoard")] public Dictionary<string, bool> SchematicsMarkPin1OnSelectedComponentByBoard { get; set; } = new();
        [JsonPropertyName("schematicsShowTracesOnSelectedComponent")] public bool SchematicsShowTracesOnSelectedComponent { get; set; } = true;
        [JsonPropertyName("schematicsShowTracesOnSelectedComponentByBoard")] public Dictionary<string, bool> SchematicsShowTracesOnSelectedComponentByBoard { get; set; } = new();
        [JsonPropertyName("schematicsImportantSignalsPanelExpanded")] public bool SchematicsImportantSignalsPanelExpanded { get; set; } = true;
        [JsonPropertyName("schematicsShowOppositeSideTraces")] public bool SchematicsShowOppositeSideTraces { get; set; } = true;
        [JsonPropertyName("schematicsShowZones")] public bool SchematicsShowZones { get; set; } = true;

        // The pins on the "Schematics" tab's board (2026-11-17, owner request: ticked "per default"): numbered while SHIFT is
        // held, in their directions' colors.
        [JsonPropertyName("schematicsNumberPinsHoldingShift")] public bool SchematicsNumberPinsHoldingShift { get; set; } = true;
        [JsonPropertyName("schematicsShowPinDirection")] public bool SchematicsShowPinDirection { get; set; } = true;
        [JsonPropertyName("downloadDataFromTestSource")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DownloadDataFromTestSource { get; set; }

        [JsonPropertyName("allowDeletionOfOrphanAndNonUsedFiles")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? AllowDeletionOfOrphanAndNonUsedFiles { get; set; }

        [JsonPropertyName("downloadOscilloscopeRecordings")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DownloadOscilloscopeRecordings { get; set; }

    }

    // ###########################################################################################
    // One board's remembered thumbnail-window state, used only while
    // UserSettings.RememberThumbnailWindowSettingsPerBoard is on - see that property's header.
    // Mirrors the single-set-of-fields shape the always-on SchematicsThumbnailsWindow* properties
    // above use (HasSchematicsThumbnailsWindowLayout etc.), one record per board key instead of one
    // for the whole app. IsDetached is stored separately from HasWindowLayout: a board can have been
    // switched to detached mode without ever having been moved/resized (still at the 420x600
    // default), and a board that was only ever embedded has neither.
    // ###########################################################################################
    public sealed class ThumbnailWindowBoardSettings
    {
        [JsonPropertyName("isDetached")] public bool IsDetached { get; set; }
        [JsonPropertyName("hasWindowLayout")] public bool HasWindowLayout { get; set; }
        [JsonPropertyName("windowState")] public string WindowState { get; set; } = "Normal";
        [JsonPropertyName("windowWidth")] public double WindowWidth { get; set; } = 420.0;
        [JsonPropertyName("windowHeight")] public double WindowHeight { get; set; } = 600.0;
        [JsonPropertyName("windowX")] public int WindowX { get; set; }
        [JsonPropertyName("windowY")] public int WindowY { get; set; }
    }

    // One schematic image of a board as CRT last showed it: its name and its image file.
    public sealed class SchematicImageSetting
    {
        [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
        [JsonPropertyName("file")] public string File { get; set; } = string.Empty;
    }

    // ###########################################################################################
    // The settings file a load could not use: where it is, and where it was moved aside to - null
    // when it was left in place (it could not be read, or not be moved), which also means nothing
    // is saved this session. See UserSettings.LoadFrom.
    // ###########################################################################################
    public sealed record UnreadableSettingsFile(string Path, string? KeptAs)
    {
        // The notice card's words (Main.SettingsNotice.cs). A value in brackets is shown in bold.
        public string NoticeText => this.KeptAs is { } keptAs
            ? $"Your settings could not be read, so CRT started with default settings. The unreadable file was kept as [{keptAs}]."
            : $"Your settings could not be read, so CRT started with default settings. The file [{this.Path}] was left as it is, and settings changed now are not saved until CRT is started again.";
    }

    // ###########################################################################################
    // Loads and saves user preferences to a JSON file in the same folder as the log file.
    // Call Load() once at startup before any settings are read.
    // ###########################################################################################
    public static class UserSettings
    {
        private static UserSettingsData _data = new();
        private static string _settingsFilePath = string.Empty;

        // The settings file this run reads and writes - the orphan cleanup never runs over a data folder holding it
        // (DataManager.UserFolderInsideDataRoot).
        internal static string SettingsFilePath => _settingsFilePath;

        public static bool AllowDeletionOfOrphanAndNonUsedFiles
        {
            get => _data.AllowDeletionOfOrphanAndNonUsedFiles ?? false;
            set
            {
                bool currentValue = _data.AllowDeletionOfOrphanAndNonUsedFiles ?? false;
                if (currentValue == value)
                    return;

                _data.AllowDeletionOfOrphanAndNonUsedFiles = value;
                Logger.Info($"Setting changed: [AllowDeletionOfOrphanAndNonUsedFiles] [{value}]");
                Save();
            }
        }

        // "Download oscilloscope recordings" (2026-12-02) - on unless it is unchecked (owner decision, 2026-12-01).
        public static bool DownloadOscilloscopeRecordings
        {
            get => _data.DownloadOscilloscopeRecordings ?? true;
            set
            {
                if ((_data.DownloadOscilloscopeRecordings ?? true) == value)
                    return;

                _data.DownloadOscilloscopeRecordings = value;
                Logger.Info($"Setting changed: [DownloadOscilloscopeRecordings] [{value}]");
                Save();
            }
        }

        public static bool DownloadDataFromTestSource
        {
            get => _data.DownloadDataFromTestSource ?? false;
            set
            {
                bool currentValue = _data.DownloadDataFromTestSource ?? false;
                if (currentValue == value)
                    return;

                _data.DownloadDataFromTestSource = value;
                Logger.Info($"Setting changed: [DownloadDataFromTestSource] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Returns whether opposite-side PCB traces should be rendered while viewing a PCB replica.
        // ###########################################################################################
        public static bool SchematicsShowOppositeSideTraces
        {
            get => _data.SchematicsShowOppositeSideTraces;
            set
            {
                if (_data.SchematicsShowOppositeSideTraces == value)
                    return;

                _data.SchematicsShowOppositeSideTraces = value;
                Logger.Info($"Setting changed: [SchematicsShowOppositeSideTraces] [{value}]");
                Save();
            }
        }

        public static bool SchematicsImportantSignalsPanelExpanded
        {
            get => _data.SchematicsImportantSignalsPanelExpanded;
            set
            {
                _data.SchematicsImportantSignalsPanelExpanded = value;
                Save();
            }
        }

        // ###########################################################################################
        // Returns whether KiCad copper zones are shown in the schematics overlay.
        // Defaults to true unless explicitly disabled by the user.
        // ###########################################################################################
        public static bool SchematicsShowZones
        {
            get => _data.SchematicsShowZones;
            set
            {
                if (_data.SchematicsShowZones == value)
                    return;

                _data.SchematicsShowZones = value;
                Logger.Info($"Setting changed: [SchematicsShowZones] [{value}]");
                Save();
            }
        }

        // "Hold SHIFT to number pins on hover and select" on the "Schematics" tab (2026-11-17) - ticked until unticked.
        public static bool SchematicsNumberPinsHoldingShift
        {
            get => _data.SchematicsNumberPinsHoldingShift;
            set
            {
                if (_data.SchematicsNumberPinsHoldingShift == value)
                    return;

                _data.SchematicsNumberPinsHoldingShift = value;
                Logger.Info($"Setting changed: [SchematicsNumberPinsHoldingShift] [{value}]");
                Save();
            }
        }

        // "Show color for pin direction" - the numbered pins in their directions' colors (2026-11-17) - ticked until unticked.
        public static bool SchematicsShowPinDirection
        {
            get => _data.SchematicsShowPinDirection;
            set
            {
                if (_data.SchematicsShowPinDirection == value)
                    return;

                _data.SchematicsShowPinDirection = value;
                Logger.Info($"Setting changed: [SchematicsShowPinDirection] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Returns whether selected-component trace preview is enabled globally.
        // ###########################################################################################
        public static bool SchematicsShowTracesOnComponentSelect
        {
            get => _data.SchematicsShowTracesOnComponentSelect;
            set
            {
                if (_data.SchematicsShowTracesOnComponentSelect == value)
                    return;

                _data.SchematicsShowTracesOnComponentSelect = value;
                Logger.Info($"Setting changed: [SchematicsShowTracesOnComponentSelect] [{value}]");
                Save();
            }
        }

        public static bool SchematicsNetConnectionsPanelExpanded
        {
            get => _data.SchematicsNetConnectionsPanelExpanded;
            set { _data.SchematicsNetConnectionsPanelExpanded = value; Save(); }
        }

        // ###########################################################################################
        // Returns true when the stored "contributorMode" is on - "Write a detailed log" was it, and CRT 3.x, reading the same
        // file, still goes by it and the two settings it came from (SyncDetailedLogLinkedSettings).
        // ###########################################################################################
        private static bool IsDetailedLogEnabled()
        {
            return _data.ContributorMode ?? false;
        }

        // ###########################################################################################
        // Migrates the removed legacy configuration checkboxes into the detailed log once - the pair
        // that became contributor mode, which became the detailed log.
        // ###########################################################################################
        private static void MigrateLegacyDetailedLogSettings()
        {
            if (_data.ContributorMode.HasValue)
            {
                return;
            }

            if (_data.ValidateDataOnLaunch == true &&
                _data.DebugLogging == true)
            {
                _data.ContributorMode = true;
            }
        }

        // ###########################################################################################
        // Keeps the removed legacy settings synchronized with the stored flag - an earlier CRT reading the same file
        // finds them as it left them. The log holds its debug lines whatever is stored (owner request, 2026-11-07:
        // "remove this checkbox and then always write this detailed logfile").
        // ###########################################################################################
        private static void SyncDetailedLogLinkedSettings()
        {
            bool isEnabled = IsDetailedLogEnabled();

            _data.ValidateDataOnLaunch = isEnabled;
            _data.DebugLogging = isEnabled;
        }

        public static event Action? InteractiveCadTraceHoverModeChanged;

        public static string InteractiveCadTraceHoverMode
        {
            get => string.Equals(_data.InteractiveCadTraceHoverMode, "Disabled", StringComparison.OrdinalIgnoreCase)
                ? "Disabled"
                : string.Equals(_data.InteractiveCadTraceHoverMode, "HoldShift", StringComparison.OrdinalIgnoreCase)
                    ? "HoldShift"
                    : "Always";
            set
            {
                string normalized = string.Equals(value, "Disabled", StringComparison.OrdinalIgnoreCase)
                    ? "Disabled"
                    : string.Equals(value, "HoldShift", StringComparison.OrdinalIgnoreCase)
                        ? "HoldShift"
                        : "Always";

                if (string.Equals(_data.InteractiveCadTraceHoverMode, normalized, StringComparison.Ordinal))
                    return;

                _data.InteractiveCadTraceHoverMode = normalized;
                Logger.Info($"Setting changed: [InteractiveCadTraceHoverMode] [{normalized}]");
                Save();
                InteractiveCadTraceHoverModeChanged?.Invoke();
            }
        }

        public static bool ComponentInfoOscilloscopeSyncEnabled
        {
            get => _data.ComponentInfoOscilloscopeSyncEnabled ?? true;
            set
            {
                _data.ComponentInfoOscilloscopeSyncEnabled = value;
                Logger.Info($"Setting changed: [OscilloscopeSyncEnabled] [{value}]");
                Save();
            }
        }

        public static bool CheckVersionOnLaunch
        {
            get => _data.CheckVersionOnLaunch ?? true;
            set
            {
                _data.CheckVersionOnLaunch = value;
                Logger.Info($"Setting changed: [CheckVersionOnLaunch] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // "Send anonymous usage statistics" on the "Configuration" tab: the daily check-in - at launch (OnlineServices.CheckInVersionAsync)
        // and on each later day CRT is left open (OnlineServices.CheckInEachDayWhileRunningAsync) - and the board views
        // (BoardViewReporter) are sent only while it is checked - checked until unchecked (owner request, 2026-12-12).
        //
        // *** UNCHECKED IS ALSO KEPT IN A FILE OF ITS OWN BESIDE THE SETTINGS (code review, 2026-12-12). *** CRT 3.x and 4.0 read and
        // write the same settings file and keep only the settings they know, so one save of theirs dropped "sendUsageStatistics" -
        // and the next CRT 4.1 read a missing value as checked and sent again, without a word; so did one starting on defaults
        // after an unreadable settings file. No CRT before 4.1 touches "<settings>.no-usage-statistics", so while it is there a
        // missing value reads as unchecked. A value in the settings file wins over it either way.
        // ###########################################################################################
        public static bool SendUsageStatistics
        {
            get => _data.SendUsageStatistics ?? !_usageStatisticsOffMarked;
            set
            {
                _data.SendUsageStatistics = value;
                Logger.Info($"Setting changed: [SendUsageStatistics] [{value}]");
                UserSettings.MarkUsageStatisticsOff(!value);

                // Nothing is sent from now on, so the day number has nothing left to do here (code review, 2026-12-12) - either
                // service's.
                if (!value)
                {
                    UserSettings.ForgetEveryDayNumber();
                }

                Save();
            }
        }

        // Whether "<settings>.no-usage-statistics" was there as the settings were read - see SendUsageStatistics.
        private static bool _usageStatisticsOffMarked;

        // The file saying usage statistics are unchecked, beside the settings file - or null with no settings file chosen.
        internal static string? UsageStatisticsOffMarkerPath =>
            string.IsNullOrEmpty(_settingsFilePath) ? null : Path.ChangeExtension(_settingsFilePath, ".no-usage-statistics");

        private static bool IsUsageStatisticsOffMarked()
        {
            try
            {
                return UserSettings.UsageStatisticsOffMarkerPath is string marker && File.Exists(marker);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not tell whether usage statistics are unchecked in their own file: [{ex.Message}]");
                return false;
            }
        }

        // The marker written (unchecked) or taken away (checked). A failure is logged and changes nothing else: the settings file
        // holds the value as well.
        private static void MarkUsageStatisticsOff(bool isOff)
        {
            _usageStatisticsOffMarked = isOff;

            if (UserSettings.UsageStatisticsOffMarkerPath is not string marker)
                return;

            try
            {
                if (isOff)
                    File.WriteAllText(marker, "CRT sends no usage statistics while this file is here - \"Send anonymous usage statistics\" is unchecked on the \"Configuration\" tab.\n");
                else
                    File.Delete(marker);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not {(isOff ? "write" : "delete")} [{marker}]: [{ex.Message}]");
            }
        }

        // The day of the last check-in the service answered, as the server counts it ("2026-12-12"), or null -
        // OnlineServices.CheckInVersionAsync sends none on a day it already has, and the look every 15 minutes
        // (OnlineServices.CheckInEachDayWhileRunningAsync) checks in again once the day has moved on. Written only as an answer
        // comes (NoteCheckedIn), so a check-in with no connection is tried again at the next look or launch. The service's this
        // CRT checks in to - see CheckInsGoToTestServer.
        public static string? LastCheckInDay => UserSettings.CheckedInDay;

        // ###########################################################################################
        // *** WHAT THE CHECK-IN REMEMBERS IS THE SERVICE'S IT GOES TO (owner decision, 2026-12-14: an alpha or a beta checks in to
        // the test instance, a release to the live service - ContributionServer.CheckInUrlFor). *** The day of the check-in
        // answered and the day number - a release's in "lastCheckInDay", "checkInDayNumber" and "checkInDayNumberDay", an alpha's or
        // a beta's in their "...Test" twins. One settings file serves both, and one set for both made a pre-release's check-in
        // stop the release's that day - the live database never counting a computer that ran both.
        //
        // A test names the service (CheckInsGoToTestServerForTests): left to the version, a test of the stored names would pass
        // on a pre-release's build and fail on the release's. What waits to be written is written as it is switched, under the
        // service it was queued under - the write carries the OTHER service's check-in over from the disk
        // (WithOtherServicesCheckIn), and a write queued for one service and made for the other would lose what was just set.
        // ###########################################################################################
        internal static bool? CheckInsGoToTestServerForTests
        {
            get => _checkInsGoToTestServerForTests;
            set
            {
                UserSettings.Flush();
                _checkInsGoToTestServerForTests = value;
            }
        }

        private static bool? _checkInsGoToTestServerForTests;

        private static bool CheckInsGoToTestServer => UserSettings.CheckInsGoToTestServerForTests ?? CRT.AppConfig.UsesTestServer;

        private static string? CheckedInDay
        {
            get => UserSettings.CheckInsGoToTestServer ? _data.LastCheckInDayTest : _data.LastCheckInDay;
            set
            {
                if (UserSettings.CheckInsGoToTestServer)
                    _data.LastCheckInDayTest = value;
                else
                    _data.LastCheckInDay = value;
            }
        }

        // The day number kept, and the day it is for - the service's.
        private static (string? Number, string? Day) KeptDayNumber
        {
            get => UserSettings.CheckInsGoToTestServer
                ? (_data.CheckInDayNumberTest, _data.CheckInDayNumberDayTest)
                : (_data.CheckInDayNumber, _data.CheckInDayNumberDay);
            set
            {
                if (UserSettings.CheckInsGoToTestServer)
                    (_data.CheckInDayNumberTest, _data.CheckInDayNumberDayTest) = value;
                else
                    (_data.CheckInDayNumber, _data.CheckInDayNumberDay) = value;
            }
        }

        // Every day number kept, either service's - usage statistics unchecked, nothing is sent to either.
        private static void ForgetEveryDayNumber()
        {
            _data.CheckInDayNumber = null;
            _data.CheckInDayNumberDay = null;
            _data.CheckInDayNumberTest = null;
            _data.CheckInDayNumberDayTest = null;
        }

        // ###########################################################################################
        // The service answered the check-in of `day`: no other is sent that day, and the day number is let go of - it was kept only
        // to be sent again unanswered (code review, 2026-12-12: kept on, it stood in the settings file, which feedback can attach).
        // ###########################################################################################
        public static void NoteCheckedIn(string day)
        {
            ArgumentNullException.ThrowIfNull(day);

            UserSettings.CheckedInDay = day;
            UserSettings.KeptDayNumber = (null, null);
            Save();
        }

        // ###########################################################################################
        // The day number the daily check-in sends on `day` ("2026-12-12", the server's day): the one kept for that day, else a new
        // one - so a check-in sent again the same day, its answer lost, sends the same number and the service counts it once
        // (OnlineServices.CheckInVersionAsync). The next day makes a new one, so nothing links the days.
        //
        // *** A NEW NUMBER IS ON THE DISK BEFORE IT IS HANDED OUT, OR NONE IS (code review, 2026-12-12). *** A number not kept is
        // a new one at every launch, and the service counts each as another installation; with none it counts the check-in by
        // connection and setup, as an older CRT's. So null when the settings are not kept this session (a file that could not be
        // read) or the write fails (a read-only file) - written off the UI thread, as every settings write is.
        // ###########################################################################################
        public static async Task<string?> CheckInDayNumberForAsync(string day)
        {
            ArgumentNullException.ThrowIfNull(day);

            if (UserSettings.KeepsDayNumberFor(day))
                return UserSettings.KeptDayNumber.Number;

            if (string.IsNullOrEmpty(_settingsFilePath))
                return null;

            string number = CheckInContract.NewDayNumber();
            UserSettings.KeptDayNumber = (number, day);

            // Not even queued (the settings could not be serialized - code review, 2026-12-12): nothing will reach the disk, and
            // the writer, holding nothing, would answer as if it had.
            bool kept = Save() && await Task.Run(UserSettings.WriteWaitingNow);

            if (kept)
                return number;

            UserSettings.KeptDayNumber = (null, null);
            Save();

            return null;
        }

        // ###########################################################################################
        // *** THE CHECK-IN ANOTHER COPY OF CRT ON THIS COMPUTER HAS DONE (code review loop, 2026-12-12, round 3). *** Each copy
        // keeps the settings it read at launch, so with the daily look two copies left open checked in on every later day, each
        // with a number of its own - counted as two installations a day, where a second copy started after the first one's
        // check-in read its day from the file and sent nothing. So before a look sends, what the settings file holds of the day's
        // check-in is read again, off the UI thread (ReadCheckInOnDisk), and taken (TakeCheckInOnDisk): a check-in answered on
        // `today`, and none is sent; a day number kept for `today` while this copy has none, and the check-in goes with that
        // number, so the service counts the two copies once.
        //
        // *** AND "Send anonymous usage statistics" UNCHECKED IN THE OTHER COPY IS TAKEN TOO (code review loop, round 4). *** The
        // page promises "Unchecked, CRT sends neither", and a copy left open sent a check-in on every later day after the setting
        // was unchecked in another one - before the daily look it sent one at its launch alone. Read as the setting itself reads
        // (SendUsageStatistics): the file's value, else unchecked while "<settings>.no-usage-statistics" is there; taken into
        // memory only (TakeUsageStatisticsUnchecked - the file and the marker say it already), so the check-in and the board views
        // stop and this copy's next save writes it as it is. Looked for at EVERY look, not only one about to send (round 5: a copy
        // that had checked in that day went on recording board views until its next day's look) - cheaply, the settings file read
        // only while the marker is there (IsUsageStatisticsUncheckedOnDisk).
        // ###########################################################################################
        internal readonly record struct CheckInOnDisk(string? AnsweredDay, string? KeptNumber, string? KeptNumberDay, bool UsageStatisticsUnchecked);

        // The day's check-in as the settings file holds it, or null when there is no file or it could not be read. Opened sharing
        // everything - this copy's own settings write must never fail on it.
        internal static CheckInOnDisk? ReadCheckInOnDisk()
        {
            string path = _settingsFilePath;

            if (string.IsNullOrEmpty(path))
                return null;

            try
            {
                if (!File.Exists(path))
                    return null;

                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                using var reader = new StreamReader(stream);

                if (JsonSerializer.Deserialize<UserSettingsData>(reader.ReadToEnd()) is not { } onDisk)
                    return null;

                bool sends = onDisk.SendUsageStatistics ?? !UserSettings.IsUsageStatisticsOffMarked();

                // The check-in of the service this copy checks in to - another copy of the other kind keeps its own.
                return UserSettings.CheckInsGoToTestServer
                    ? new CheckInOnDisk(onDisk.LastCheckInDayTest, onDisk.CheckInDayNumberTest, onDisk.CheckInDayNumberDayTest, UsageStatisticsUnchecked: !sends)
                    : new CheckInOnDisk(onDisk.LastCheckInDay, onDisk.CheckInDayNumber, onDisk.CheckInDayNumberDay, UsageStatisticsUnchecked: !sends);
            }
            catch (Exception ex)
            {
                Logger.Info($"The settings file could not be read for a check-in another copy of CRT may have done: [{ex.Message}]");
                return null;
            }
        }

        // Whether "Send anonymous usage statistics" is unchecked on disk - by another copy of CRT - as the setting would read it at a
        // launch now: the settings file read only while the marker beside it is there, which unchecking always writes.
        internal static bool IsUsageStatisticsUncheckedOnDisk() =>
            UserSettings.IsUsageStatisticsOffMarked() && UserSettings.ReadCheckInOnDisk() is { UsageStatisticsUnchecked: true };

        // "Send anonymous usage statistics" unchecked here too, as another copy unchecked it - in memory alone, the file and the
        // marker saying it already. False when it was unchecked here already.
        internal static bool TakeUsageStatisticsUnchecked()
        {
            if (!UserSettings.SendUsageStatistics)
                return false;

            _data.SendUsageStatistics = false;
            _usageStatisticsOffMarked = true;
            UserSettings.ForgetEveryDayNumber();
            Logger.Info("\"Send anonymous usage statistics\" was unchecked in another copy of CRT on this computer, and is unchecked here too from now on");

            return true;
        }

        // What ReadCheckInOnDisk found of the day's check-in, taken for `today` - see above. Nothing is saved: the file holds it
        // already. Its UsageStatisticsUnchecked is the caller's (OnlineServices.CheckInIfDueAsync).
        internal static void TakeCheckInOnDisk(string today, CheckInOnDisk onDisk)
        {
            ArgumentNullException.ThrowIfNull(today);

            if (string.Equals(onDisk.AnsweredDay, today, StringComparison.Ordinal))
            {
                if (!string.Equals(UserSettings.CheckedInDay, today, StringComparison.Ordinal))
                {
                    UserSettings.CheckedInDay = today;
                    UserSettings.KeptDayNumber = (null, null);
                    Logger.Info($"No online check-in - another copy of CRT on this computer checked in already today [{today}]");
                }

                return;
            }

            if (!string.Equals(UserSettings.KeptDayNumber.Day, today, StringComparison.Ordinal)
                && string.Equals(onDisk.KeptNumberDay, today, StringComparison.Ordinal)
                && CheckInContract.IsDayNumber(onDisk.KeptNumber))
            {
                UserSettings.KeptDayNumber = (onDisk.KeptNumber, today);
            }
        }

        // Whether a day number is kept for `day` - another copy's, taken from the file, or this copy's own.
        internal static bool KeepsDayNumberFor(string day) =>
            UserSettings.KeptDayNumber is { Number: var number, Day: var kept }
            && string.Equals(kept, day, StringComparison.Ordinal)
            && CheckInContract.IsDayNumber(number);

        // The settings waiting to be written, written now - false when the write did not reach the disk.
        private static bool WriteWaitingNow()
        {
            try
            {
                return UserSettings.Writer.Flush();
            }
            catch (Exception ex)
            {
                Logger.Warning($"The settings waiting to be written could not be written - [{ex.Message}]");
                return false;
            }
        }

        public static bool SchematicsLabelsPanelExpanded
        {
            get => _data.SchematicsLabelsPanelExpanded;
            set { _data.SchematicsLabelsPanelExpanded = value; Save(); }
        }

        public static bool SchematicsBoardSettingsPanelExpanded
        {
            get => _data.SchematicsBoardSettingsPanelExpanded;
            set { _data.SchematicsBoardSettingsPanelExpanded = value; Save(); }
        }

        public static bool SchematicsGlobalSettingsPanelExpanded
        {
            get => _data.SchematicsGlobalSettingsPanelExpanded;
            set { _data.SchematicsGlobalSettingsPanelExpanded = value; Save(); }
        }

        public static bool SchematicsPanHintSeen
        {
            get => _data.SchematicsPanHintSeen;
            set { _data.SchematicsPanHintSeen = value; Save(); }
        }

        // ###########################################################################################
        // The version of a tab's introduction tour last seen here - null when it never was (Main.Tours.cs).
        // ###########################################################################################
        public static string? IntroductionTourSeen(string tab) =>
            (_data.IntroductionToursSeen ??= new()).TryGetValue(tab, out string? version) ? version : null;

        // The headlines of the steps of a tab's tour its last showing left out - empty for none.
        public static IReadOnlyList<string> IntroductionTourStepsLeftOut(string tab) =>
            (_data.IntroductionTourStepsLeftOut ??= new()).TryGetValue(tab, out List<string>? steps) && steps is not null ? steps : [];

        // ###########################################################################################
        // A tab's tour seen at `version` - and, from a tour that ended, the steps it left out (null leaves them as they
        // are). Saved once.
        // ###########################################################################################
        public static void SetIntroductionTourSeen(string tab, string version, IReadOnlyList<string>? stepsLeftOut = null)
        {
            Dictionary<string, string> seen = _data.IntroductionToursSeen ??= new();
            Dictionary<string, List<string>> left = _data.IntroductionTourStepsLeftOut ??= new();

            bool versionChanged = !(seen.TryGetValue(tab, out string? was) && string.Equals(was, version, StringComparison.Ordinal));
            bool leftOutChanged = stepsLeftOut is not null && !UserSettings.IntroductionTourStepsLeftOut(tab).SequenceEqual(stepsLeftOut, StringComparer.Ordinal);

            if (!versionChanged && !leftOutChanged)
                return;

            seen[tab] = version;

            if (leftOutChanged)
            {
                if (stepsLeftOut!.Count == 0)
                {
                    left.Remove(tab);
                }
                else
                {
                    left[tab] = stepsLeftOut.ToList();
                }
            }

            Logger.Info($"Setting changed: [IntroductionToursSeen] [{tab}] [{version}]{(leftOutChanged ? $" [left out: {stepsLeftOut!.Count}]" : string.Empty)}");
            Save();
        }

        // "Take the introduction tours again" (the "Configuration" tab): every tab's tour as never seen.
        public static void ForgetIntroductionToursSeen()
        {
            Dictionary<string, string> seen = _data.IntroductionToursSeen ??= new();
            Dictionary<string, List<string>> left = _data.IntroductionTourStepsLeftOut ??= new();

            if (seen.Count == 0 && left.Count == 0)
                return;

            seen.Clear();
            left.Clear();
            Logger.Info("Setting changed: [IntroductionToursSeen] [none]");
            Save();
        }

        // When the user's own oscilloscope model `vendor` + `seriesOrModel` was last sent in - null
        // when never (see OscilloscopeModelsSent above).
        public static string? GetOscilloscopeModelSent(string vendor, string seriesOrModel) =>
            (_data.OscilloscopeModelsSent ??= new()).TryGetValue(UserSettings.ScopeModelKey(vendor, seriesOrModel), out string? date) ? date : null;

        public static void SetOscilloscopeModelSent(string vendor, string seriesOrModel, string date)
        {
            (_data.OscilloscopeModelsSent ??= new())[UserSettings.ScopeModelKey(vendor, seriesOrModel)] = date;
            Logger.Info($"Setting changed: [OscilloscopeModelsSent] [{vendor.Trim()} {seriesOrModel.Trim()}] [{date}]");
            Save();
        }

        private static string ScopeModelKey(string vendor, string seriesOrModel) =>
            $"{vendor.Trim()}\n{seriesOrModel.Trim()}".ToLowerInvariant();

        // ###########################################################################################
        // "Test deep capture" passed on the oscilloscope model `vendor` + `seriesOrModel` - null when it never has here (see
        // DeepCaptureTestsPassed above). Kept, it holds whatever the model's values are now: DeepCaptureTestPass.MeasuredFor says
        // whether it still counts.
        // ###########################################################################################
        public static Handlers.Oscilloscope.DeepCaptureTestPass? DeepCaptureTestPassed(string vendor, string seriesOrModel) =>
            (_data.DeepCaptureTestsPassed ??= new()).TryGetValue(UserSettings.ScopeModelKey(vendor, seriesOrModel), out Handlers.Oscilloscope.DeepCaptureTestPass? pass)
                ? pass
                : null;

        public static void SetDeepCaptureTestPassed(string vendor, string seriesOrModel, Handlers.Oscilloscope.DeepCaptureTestPass pass)
        {
            (_data.DeepCaptureTestsPassed ??= new())[UserSettings.ScopeModelKey(vendor, seriesOrModel)] = pass;
            Logger.Info($"Setting changed: [DeepCaptureTestsPassed] [{vendor.Trim()} {seriesOrModel.Trim()}] [{pass.ScreenDivisions} divisions, {pass.ReadBytesPerSecond:0} B/s]");
            Save();
        }

        // A model renamed takes its pass along - its values are what it was tested with, whatever it is called.
        public static void MoveDeepCaptureTestPassed(string fromVendor, string fromSeriesOrModel, string toVendor, string toSeriesOrModel)
        {
            Dictionary<string, Handlers.Oscilloscope.DeepCaptureTestPass> passed = _data.DeepCaptureTestsPassed ??= new();
            string from = UserSettings.ScopeModelKey(fromVendor, fromSeriesOrModel);
            string to = UserSettings.ScopeModelKey(toVendor, toSeriesOrModel);

            if (from == to || !passed.Remove(from, out Handlers.Oscilloscope.DeepCaptureTestPass? pass))
                return;

            passed[to] = pass;
            Logger.Info($"Setting changed: [DeepCaptureTestsPassed] [{fromVendor.Trim()} {fromSeriesOrModel.Trim()}] moved to [{toVendor.Trim()} {toSeriesOrModel.Trim()}]");
            Save();
        }

        public static bool BlinkSelected
        {
            get => _data.BlinkSelected;
            set
            {
                _data.BlinkSelected = value;
                Logger.Info($"Setting changed: [BlinkSelected] [{value}]");
                Save();
            }
        }

        public static event Action<bool>? CheckDataOnLaunchChanged;


        public static bool CheckDataOnLaunch
        {
            get => _data.CheckDataOnLaunch ?? true;
            set
            {
                bool currentValue = _data.CheckDataOnLaunch ?? true;
                if (currentValue == value)
                    return;

                _data.CheckDataOnLaunch = value;
                Logger.Info($"Setting changed: [CheckDataOnLaunch] [{value}]");
                Save();
                CheckDataOnLaunchChanged?.Invoke(value);
            }
        }

        public static bool ShowDevelopmentVersionNotification
        {
            get => _data.ShowDevelopmentVersionNotification ?? false; // Default is false
            set
            {
                _data.ShowDevelopmentVersionNotification = value;
                Logger.Info($"Setting changed: [ShowDevelopmentVersionNotification] [{value}]");
                Save();
            }
        }

        public static bool AllowAlphaVersionNotification
        {
            get => _data.AllowAlphaVersionNotification ?? false; // Default is false
            set
            {
                _data.AllowAlphaVersionNotification = value;
                Logger.Info($"Setting changed: [AllowAlphaVersionNotification] [{value}]");
                Save();
            }
        }

        public static bool MultipleInstancesForComponentPopup
        {
            get => _data.MultipleInstancesForComponentPopup ?? false;
            set
            {
                _data.MultipleInstancesForComponentPopup = value;
                Logger.Info($"Setting changed: [MultipleInstancesForComponentPopup] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // "Detach pinout image in component info popup" (owner request, 2026-11-07): the pinout - drawing and pins - in a
        // window of its own beside the popup. Raises DetachPinoutChanged, so an open popup follows at once.
        // ###########################################################################################
        public static event Action? DetachPinoutChanged;

        // The last fatal crash report said at launch (Main.Problems.cs) - CrashLogger's time text.
        public static string? LastCrashReportSaid
        {
            get => _data.LastCrashReportSaid;
            set
            {
                if (string.Equals(_data.LastCrashReportSaid, value, StringComparison.Ordinal))
                {
                    return;
                }

                _data.LastCrashReportSaid = value;
                Logger.Info($"Setting changed: [LastCrashReportSaid] [{value}]");
                Save();
            }
        }

        public static bool DetachPinoutInComponentPopup
        {
            get => _data.DetachPinoutInComponentPopup ?? false;
            set
            {
                if ((_data.DetachPinoutInComponentPopup ?? false) == value)
                {
                    return;
                }

                _data.DetachPinoutInComponentPopup = value;
                Logger.Info($"Setting changed: [DetachPinoutInComponentPopup] [{value}]");
                Save();
                DetachPinoutChanged?.Invoke();
            }
        }

        // The pinout window's place, one for all - read-only; written by SavePinoutWindowPlace.
        public static bool HasPinoutWindowPlace => _data.HasPinoutWindowPlace;
        public static int PinoutWindowX => _data.PinoutWindowX;
        public static int PinoutWindowY => _data.PinoutWindowY;

        public static void SavePinoutWindowPlace(int x, int y)
        {
            _data.HasPinoutWindowPlace = true;
            _data.PinoutWindowX = x;
            _data.PinoutWindowY = y;
            Logger.Info($"Setting changed: [PinoutWindowPlace] [Position: {x},{y}]");
            Save();
        }

        public static bool DetachSchematicsThumbnails
        {
            get => _data.DetachSchematicsThumbnails ?? false;
            set
            {
                _data.DetachSchematicsThumbnails = value;
                Logger.Info($"Setting changed: [DetachSchematicsThumbnails] [{value}]");
                Save();
            }
        }

        public static bool RememberThumbnailWindowSettingsPerBoard
        {
            get => _data.RememberThumbnailWindowSettingsPerBoard ?? false;
            set
            {
                _data.RememberThumbnailWindowSettingsPerBoard = value;
                Logger.Info($"Setting changed: [RememberThumbnailWindowSettingsPerBoard] [{value}]");
                Save();
            }
        }

        public static bool EnableNetworkConnectedOscilloscopeTab
        {
            get => _data.EnableNetworkConnectedOscilloscopeTab ?? true; // Default is true
            set
            {
                _data.EnableNetworkConnectedOscilloscopeTab = value;
                Logger.Info($"Setting changed: [EnableNetworkConnectedOscilloscopeTab] [{value}]");
                Save();
            }
        }

        public static bool EnableMiniproExperimentalMode
        {
            get => _data.EnableMiniproExperimentalMode ?? true; // Default is true
            set
            {
                _data.EnableMiniproExperimentalMode = value;
                Logger.Info($"Setting changed: [EnableMiniproExperimentalMode] [{value}]");
                Save();
            }
        }

        public static bool EnableMiniproExperimentalDemoMode
        {
            get => _data.EnableMiniproExperimentalDemoMode ?? false; // Default is false
            set
            {
                _data.EnableMiniproExperimentalDemoMode = value;
                Logger.Info($"Setting changed: [EnableMiniproExperimentalDemoMode] [{value}]");
                Save();
            }
        }

        public static bool EnableWorklog
        {
            get => _data.EnableWorklog ?? true; // Default is true
            set
            {
                _data.EnableWorklog = value;
                Logger.Info($"Setting changed: [EnableWorklog] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // "View as officially published" (NewContributeStrategy.md Phase 2, session 2b) - when on,
        // DataManager.LoadBoardDataAsync stops overlaying a local draft onto the board it loads, so
        // a contributor can always confirm what everyone else actually sees. Default is false: a
        // draft that exists should normally be visible, since that is the entire point of drafting
        // locally rather than blind.
        // ###########################################################################################
        public static bool ViewOfficialPublishedOnly
        {
            get => _data.ViewOfficialPublishedOnly ?? false; // Default is false
            set
            {
                _data.ViewOfficialPublishedOnly = value;
                Logger.Info($"Setting changed: [ViewOfficialPublishedOnly] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Whether the Maintainer tab is shown (2026-09-29: CRT Maintainer became a tab in CRT). OFF
        // by default: it needs a maintainer account, which almost nobody running CRT has, and a tab
        // opening on a sign-in screen for an account they cannot get would only confuse them. A
        // maintainer ticks it once in the Configuration tab.
        // ###########################################################################################
        public static bool EnableMaintainerTab
        {
            get => _data.EnableMaintainerTab ?? false; // Default is false
            set
            {
                _data.EnableMaintainerTab = value;
                Logger.Info($"Setting changed: [EnableMaintainerTab] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // *** HIDE THE MAINTAINER TAB WHILE NOTHING IS WAITING (owner request, 2026-10-01). *** With
        // this on, the tab is shown only while its badge has a number - the badge counts exactly the
        // work this account has to do (MaintainerModes.TabAttention: the review queue plus BETA >
        // Prod, and an administrator's oscilloscope models waiting), so no badge means nothing to do
        // and a tab that is only in the way.
        //
        // OFF by default, and it does nothing at all unless EnableMaintainerTab is on too - this
        // narrows that setting rather than replacing it. A maintainer who wants the tab permanently
        // leaves this unticked.
        // ###########################################################################################
        public static bool ShowMaintainerTabOnlyWhenWorkWaiting
        {
            get => _data.ShowMaintainerTabOnlyWhenWorkWaiting ?? false; // Default is false
            set
            {
                _data.ShowMaintainerTabOnlyWhenWorkWaiting = value;
                Logger.Info($"Setting changed: [ShowMaintainerTabOnlyWhenWorkWaiting] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // The Maintainer tab's table: the colour-key pills picked as its filter, as the maintainer
        // last picked them (the PICK, BoardTableEditor.FilterWanted - not what the table open now
        // happens to show). It was a "Show changes only" check box until 2026-10-02 (owner request:
        // the pills became the filter); a saved "on" reads as the same rows - Added, Modified and
        // Deleted (BoardTableRowFilter.Changes) - and a saved "Flagged" as Warnings, which is what
        // those rows became on 2026-10-03. Carried over once from the separate
        // application's own settings file by MaintainerSettingsMigration.
        // ###########################################################################################
        public static BoardTableRowKinds MaintainerTableFilter
        {
            get => _data.MaintainerTableFilter is string saved
                ? BoardTableRowFilter.Parse(saved)
                : _data.MaintainerShowChangesOnly == true ? BoardTableRowFilter.Changes : BoardTableRowKinds.None;
            set
            {
                if (_data.MaintainerTableFilter is not null && MaintainerTableFilter == value)
                    return;

                _data.MaintainerTableFilter = BoardTableRowFilter.Format(value);
                _data.MaintainerShowChangesOnly = null;
                Logger.Info($"Setting changed: [MaintainerTableFilter] [{_data.MaintainerTableFilter}]");
                Save();
            }
        }

        // ###########################################################################################
        // The Boards screen's "Compare sources" box (owner request, 2026-10-09: "do keep the checkbox
        // as last state") - ticked, a board's table is coloured against the other data source. Off
        // until ticked. Handed to the tab by Main (TabMaintainer.UseRememberedComparison).
        // ###########################################################################################
        public static bool MaintainerCompareSources
        {
            get => _data.MaintainerCompareSources == true;
            set
            {
                if (MaintainerCompareSources == value)
                    return;

                _data.MaintainerCompareSources = value;
                Logger.Info($"Setting changed: [MaintainerCompareSources] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // The Maintainer tab's two queue screens open on the entry
        // looked at last, while it is still listed (owner request, 2026-09-30; MaintainerModes
        // .EntryToOpen): the submission's id and the BETA board's id. Null for none. Not logged -
        // they change on every click in either list.
        // ###########################################################################################
        public static long? MaintainerLastSubmissionId
        {
            get => _data.MaintainerLastSubmissionId;
            set
            {
                if (_data.MaintainerLastSubmissionId == value)
                    return;

                _data.MaintainerLastSubmissionId = value;
                Save();
            }
        }

        public static string? MaintainerLastBetaBoardId
        {
            get => _data.MaintainerLastBetaBoardId;
            set
            {
                if (string.Equals(_data.MaintainerLastBetaBoardId, value, StringComparison.Ordinal))
                    return;

                _data.MaintainerLastBetaBoardId = value;
                Save();
            }
        }

        // ###########################################################################################
        // The board the Maintainer tab's Boards screen was last on, which the tab opens on when
        // nothing waits in either queue (owner request, 2026-10-04: "go to "Systems" and show the
        // last selected system"). Null for none. Not logged, like the two above.
        // ###########################################################################################
        public static string? MaintainerLastBoardId
        {
            get => _data.MaintainerLastBoardId;
            set
            {
                if (string.Equals(_data.MaintainerLastBoardId, value, StringComparison.Ordinal))
                    return;

                _data.MaintainerLastBoardId = value;
                Save();
            }
        }

        public static event Action? WorkbooksScopeChanged;

        // ###########################################################################################
        // Which devices and workbooks the "Workbooks" tab lists (MyDevicesScope): every one
        // ("AllBoards"), those of the hardware shown ("CurrentHardware", 2026-11-06), or those of the
        // board shown ("CurrentBoard", the original and default behaviour). Set from the
        // Configuration tab's radio group below "Enable Worklog".
        // ###########################################################################################
        public static string WorkbooksScope
        {
            get => MyDevicesScope.Normalise(_data.WorkbooksScope);
            set
            {
                string normalized = MyDevicesScope.Normalise(value);

                if (string.Equals(_data.WorkbooksScope, normalized, StringComparison.Ordinal))
                    return;

                _data.WorkbooksScope = normalized;
                Logger.Info($"Setting changed: [WorkbooksScope] [{normalized}]");
                Save();
                WorkbooksScopeChanged?.Invoke();
            }
        }

        public static event Action? DeviceSortingChanged;

        // ###########################################################################################
        // The order "My devices" and the worklog bar's "Device" drop-down list the devices in (OwnedDeviceSorting) - by
        // name (the default), by hardware, board and name, or as dragged by hand. Set from the Configuration tab's
        // "Sorting of devices" (owner request, 2026-11-07); raises DeviceSortingChanged, so the lists follow at once.
        // ###########################################################################################
        public static string DeviceSorting
        {
            get => OwnedDeviceSorting.Normalise(_data.DeviceSorting);
            set
            {
                string normalized = OwnedDeviceSorting.Normalise(value);

                if (string.Equals(_data.DeviceSorting, normalized, StringComparison.Ordinal))
                    return;

                _data.DeviceSorting = normalized;
                Logger.Info($"Setting changed: [DeviceSorting] [{normalized}]");
                Save();
                DeviceSortingChanged?.Invoke();
            }
        }

        public static event Action? WorklogCurrencyChanged;

        // ###########################################################################################
        // The ISO 4217 currency code every cost in a workbook is printed with - chosen in the
        // Configuration tab by picking the country the user works in, and stored as the code rather
        // than the country (see WorklogCurrency for why).
        //
        // Raises WorklogCurrencyChanged so the surfaces already on screen reprint their figures:
        // the Workbooks tab's summary strip and entry cards are built once per refresh and would
        // otherwise keep showing the previous code until something else happened to rebuild them.
        // Like WorkbooksScope, the setter returns early on an unchanged value, so re-selecting the
        // country already chosen costs no save and no rebuild.
        //
        // The getter normalizes rather than trusting the stored string: settings.json is a plain
        // file a user can edit, and a code naming no country here would print as itself beside every
        // cost in an exported PDF.
        // ###########################################################################################
        public static string WorklogCurrencyCode
        {
            get => WorklogCurrency.NormalizeCode(_data.WorklogCurrencyCode);
            set
            {
                string normalized = WorklogCurrency.NormalizeCode(value);

                if (string.Equals(_data.WorklogCurrencyCode, normalized, StringComparison.Ordinal))
                    return;

                _data.WorklogCurrencyCode = normalized;
                Logger.Info($"Setting changed: [WorklogCurrencyCode] [{normalized}]");
                Save();
                WorklogCurrencyChanged?.Invoke();
            }
        }

        // ###########################################################################################
        // Sort order for the worklog entry editor's Comments list. Defaults to newest-first, matching
        // the editor's in-memory default before this was persisted.
        // ###########################################################################################
        public static bool WorklogCommentsSortNewestFirst
        {
            get => _data.WorklogCommentsSortNewestFirst ?? true;
            set
            {
                if ((_data.WorklogCommentsSortNewestFirst ?? true) == value)
                    return;

                _data.WorklogCommentsSortNewestFirst = value;
                Logger.Info($"Setting changed: [WorklogCommentsSortNewestFirst] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Sort order for the worklog entry editor's Work done list. Defaults to newest-first, matching
        // the editor's in-memory default before this was persisted.
        // ###########################################################################################
        public static bool WorklogWorkDoneSortNewestFirst
        {
            get => _data.WorklogWorkDoneSortNewestFirst ?? true;
            set
            {
                if ((_data.WorklogWorkDoneSortNewestFirst ?? true) == value)
                    return;

                _data.WorklogWorkDoneSortNewestFirst = value;
                Logger.Info($"Setting changed: [WorklogWorkDoneSortNewestFirst] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Whether the top-bar's "Show worklogs" checkbox should default to checked. Defaults to
        // true so the entries list overlay shows automatically. This is the checkbox's own
        // preferred value, not whether it is currently showing entries for the board on screen -
        // RefreshWorklogBar forces it unchecked whenever there is no workbook, or a different one
        // than it was showing, to avoid displaying entries for a workbook the user is no longer
        // looking at.
        // ###########################################################################################
        public static bool WorklogShowEntriesChecked
        {
            get => _data.WorklogShowEntriesChecked ?? true;
            set
            {
                if ((_data.WorklogShowEntriesChecked ?? true) == value)
                    return;

                _data.WorklogShowEntriesChecked = value;
                Logger.Info($"Setting changed: [WorklogShowEntriesChecked] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // The device the worklog bar's "Device" drop-down narrows its "Workbook" drop-down to - null for
        // "Show workbooks for all devices", which it is until something else is picked (owner request,
        // 2026-11-06: "per default if never set before"). An id no device has any more reads as all
        // (Main.FillBarPickers).
        // ###########################################################################################
        public static int? WorklogBarDeviceId
        {
            get => _data.WorklogBarDeviceId;
            set
            {
                if (_data.WorklogBarDeviceId == value)
                    return;

                _data.WorklogBarDeviceId = value;
                Logger.Info($"Setting changed: [WorklogBarDeviceId] [{(value is { } id ? $"#{id}" : "all devices")}]");
                Save();
            }
        }

        public static double LeftPanelWidth
        {
            get => _data.LeftPanelWidth;
            set
            {
                _data.LeftPanelWidth = value;
                Logger.Info($"Setting changed: [LeftPanelWidth] [{value:F1}]");
                Save();
            }
        }

        public static double WorkbooksLeftPanelWidth
        {
            get => _data.WorkbooksLeftPanelWidth;
            set
            {
                _data.WorkbooksLeftPanelWidth = value;
                Logger.Info($"Setting changed: [WorkbooksLeftPanelWidth] [{value:F1}]");
                Save();
            }
        }

        public static double WorkbooksEntryListWidth
        {
            get => _data.WorkbooksEntryListWidth;
            set
            {
                _data.WorkbooksEntryListWidth = value;
                Logger.Info($"Setting changed: [WorkbooksEntryListWidth] [{value:F1}]");
                Save();
            }
        }

        public static bool WorkbooksSummaryExpanded
        {
            get => _data.WorkbooksSummaryExpanded;
            set
            {
                _data.WorkbooksSummaryExpanded = value;
                Logger.Info($"Setting changed: [WorkbooksSummaryExpanded] [{value}]");
                Save();
            }
        }

        public static bool KiCadImportAddsComponents
        {
            get => _data.KiCadImportAddsComponents;
            set
            {
                _data.KiCadImportAddsComponents = value;
                Logger.Info($"Setting changed: [KiCadImportAddsComponents] [{value}]");
                Save();
            }
        }

        public static double ConfigurationCataloguePanelWidth
        {
            get => _data.ConfigurationCataloguePanelWidth;
            set
            {
                _data.ConfigurationCataloguePanelWidth = value;
                Logger.Info($"Setting changed: [ConfigurationCataloguePanelWidth] [{value:F1}]");
                Save();
            }
        }

        // ###########################################################################################
        // The Contribute tab's dragged widths (owner request, 2026-10-29) - the board's own, else the
        // one dragged last on any board (ContributeWidths.For). `boardKey` is "<hardware>|<board>".
        // A list a settings file has as null (written by hand, or damaged) is an empty one, as the
        // other lists' are (code review, 2026-10-30: ContributeWidths.For threw, from every board shown).
        // ###########################################################################################
        public static double ContributeNavWidthFor(string boardKey) =>
            ContributeWidths.For(_data.ContributeNavWidthByBoard ??= new(), _data.ContributeNavWidth, boardKey, ContributeWidths.NavRange);

        public static void RememberContributeNavWidth(string boardKey, double width)
        {
            _data.ContributeNavWidth = ContributeWidths.Remember(_data.ContributeNavWidthByBoard ??= new(), boardKey, width, ContributeWidths.NavRange);
            Logger.Info($"Setting changed: [ContributeNavWidth] [{boardKey}] [{_data.ContributeNavWidth:F1}]");
            Save();
        }

        public static double ContributeImagePreviewWidthFor(string boardKey) =>
            ContributeWidths.For(_data.ContributeImagePreviewWidthByBoard ??= new(), _data.ContributeImagePreviewWidth, boardKey, ContributeWidths.PreviewRange);

        public static void RememberContributeImagePreviewWidth(string boardKey, double width)
        {
            _data.ContributeImagePreviewWidth = ContributeWidths.Remember(_data.ContributeImagePreviewWidthByBoard ??= new(), boardKey, width, ContributeWidths.PreviewRange);
            Logger.Info($"Setting changed: [ContributeImagePreviewWidth] [{boardKey}] [{_data.ContributeImagePreviewWidth:F1}]");
            Save();
        }

        // ###########################################################################################
        // Rebuilds both catalogue key sets with the case-insensitive comparer they are declared
        // with. Needed because System.Text.Json constructs its OWN HashSet for a collection
        // property and assigns it, so the comparer on the field initializer is thrown away on every
        // load - leaving an ordinal set that treats "Commodore 64|250407" and "commodore 64|250407"
        // as different keys, which silently un-hides an item the user hid if the synced data ever
        // recases a name, with no orphaned entry visible anywhere to clear.
        //
        // Deliberately NOT a migration: nothing is written back, the sets are simply rebuilt in
        // memory on each load. A duplicate that differs only in case (possible in a hand-edited
        // settings file) collapses into one entry, which is the correct reading of it.
        // ###########################################################################################
        private static void NormalizeCatalogueKeySets()
        {
            _data.CatalogueUncheckedKeys =
                new HashSet<string>(_data.CatalogueUncheckedKeys ?? new HashSet<string>(), CatalogueVisibility.KeyComparer);

            _data.CatalogueCollapsedKeys =
                new HashSet<string>(_data.CatalogueCollapsedKeys ?? new HashSet<string>(), CatalogueVisibility.KeyComparer);
        }

        // ###########################################################################################
        // Which hardware/board/schematic keys are UNchecked (hidden) in the Configuration tab's
        // catalogue tree - see CatalogueVisibility for the key format and the ancestor-AND
        // visibility rule applied to these. Unlisted keys default to checked; the app asks
        // CatalogueVisibility about CatalogueUncheckedKeysSnapshot, never a key-by-key getter.
        // ###########################################################################################
        public static void SetCatalogueKeyChecked(string key, bool isChecked)
        {
            bool changed = isChecked
                ? _data.CatalogueUncheckedKeys.Remove(key)
                : _data.CatalogueUncheckedKeys.Add(key);

            if (!changed)
            {
                return;
            }

            Logger.Info($"Setting changed: [CatalogueUncheckedKeys] [{key}] [{(isChecked ? "checked" : "unchecked")}]");
            Save();
        }

        // A COPY, taken now (code review, 2026-10-13): the board load reads it on a pool thread
        // while a click on the Configuration tab can change the live set on the UI thread, and a
        // HashSet read while it is written can throw or answer wrongly. Same comparer as the set.
        public static IReadOnlySet<string> CatalogueUncheckedKeysSnapshot =>
            new HashSet<string>(_data.CatalogueUncheckedKeys, CatalogueVisibility.KeyComparer);

        // ###########################################################################################
        // Which hardware/board rows are collapsed in the Configuration tab's catalogue tree.
        // Unlisted keys default to expanded.
        // ###########################################################################################
        public static void SetCatalogueKeyCollapsed(string key, bool isCollapsed)
        {
            bool changed = isCollapsed
                ? _data.CatalogueCollapsedKeys.Add(key)
                : _data.CatalogueCollapsedKeys.Remove(key);

            if (!changed)
            {
                return;
            }

            Logger.Info($"Setting changed: [CatalogueCollapsedKeys] [{key}] [{(isCollapsed ? "collapsed" : "expanded")}]");
            Save();
        }

        // A copy, like CatalogueUncheckedKeysSnapshot.
        public static IReadOnlySet<string> CatalogueCollapsedKeysSnapshot =>
            new HashSet<string>(_data.CatalogueCollapsedKeys, CatalogueVisibility.KeyComparer);

        // ###########################################################################################
        // "Light" or "Dark" - nothing else since 2026-11-17 (owner request: "only support light and dark themes"). A
        // "UserPreference" an earlier CRT stored reads as "Light", the theme it was drawn over, and stays stored as it is until
        // another theme is picked - a theme picked again that reads the same is written, so the file then says what is shown.
        // ###########################################################################################
        public static string ThemeVariant
        {
            get => string.Equals(_data.ThemeVariant, "Dark", StringComparison.OrdinalIgnoreCase) ? "Dark" : "Light";
            set
            {
                var normalized = string.Equals(value, "Dark", StringComparison.OrdinalIgnoreCase) ? "Dark" : "Light";

                if (string.Equals(_data.ThemeVariant, normalized, StringComparison.Ordinal))
                    return;

                _data.ThemeVariant = normalized;
                Logger.Info($"Setting changed: [Theme] [{normalized}]");
                Save();
            }
        }

        public static string ContactEmail
        {
            get => _data.ContactEmail ?? string.Empty;
            set
            {
                string normalized = value?.Trim() ?? string.Empty;

                if (string.Equals(_data.ContactEmail, normalized, StringComparison.Ordinal))
                    return;

                _data.ContactEmail = normalized;
                Logger.Info($"Setting changed: [ContactEmail] [{(string.IsNullOrWhiteSpace(normalized) ? "empty" : "set")}]");
                Save();
            }
        }

        // ###########################################################################################
        // The name and contact this user is credited by (see CreditName in the data above) - set
        // together, once a credit naming them has gone into a draft. A blank name keeps both as they
        // were: nobody is credited by nothing.
        // ###########################################################################################
        public static string CreditName => _data.CreditName ?? string.Empty;

        public static string CreditContact => _data.CreditContact ?? string.Empty;

        public static void RememberCreditIdentity(string? name, string? contact)
        {
            string trimmedName = name?.Trim() ?? string.Empty;
            string trimmedContact = contact?.Trim() ?? string.Empty;

            if (trimmedName.Length == 0 ||
                (string.Equals(_data.CreditName, trimmedName, StringComparison.Ordinal) &&
                 string.Equals(_data.CreditContact, trimmedContact, StringComparison.Ordinal)))
                return;

            _data.CreditName = trimmedName;
            _data.CreditContact = trimmedContact;
            Logger.Info("Setting changed: [CreditName] [set]");
            Save();
        }

        public static string Region
        {
            get => _data.Region;
            set
            {
                _data.Region = value;
                Logger.Info($"Setting changed: [Region] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // The region last picked on a board that is not PAL or NTSC (2026-11-09: a board may come in regions of its own) -
        // null for none. "region" is the one CRT 3.x reads, so it only ever holds PAL or NTSC.
        // ###########################################################################################
        public static string? RegionOfBoard(string boardKey) =>
            (_data.RegionByBoard ??= new()).TryGetValue(boardKey, out string? region) ? region : null;

        public static void SetRegionOfBoard(string boardKey, string? region)
        {
            Dictionary<string, string> byBoard = _data.RegionByBoard ??= new();
            bool changes = string.IsNullOrWhiteSpace(region)
                ? byBoard.Remove(boardKey)
                : !byBoard.TryGetValue(boardKey, out string? was) || !string.Equals(was, region, StringComparison.Ordinal);

            if (!string.IsNullOrWhiteSpace(region))
            {
                byBoard[boardKey] = region;
            }

            if (changes)
            {
                Save();
            }
        }

        // ###########################################################################################
        // The oscilloscope collection the component info window collects captures into, per board (2026-11-26; its local id,
        // CollectionStore) - null for none. Kept for the board, so a popup opened another day goes on filling the same one.
        // Named "...ByBoard", so a board renamed takes it along (BoardKeyMove).
        // ###########################################################################################
        public static string? CollectionOfBoard(string boardKey) =>
            (_data.CollectionByBoard ??= new()).TryGetValue(boardKey, out string? localId) ? localId : null;

        public static void SetCollectionOfBoard(string boardKey, string? localId)
        {
            Dictionary<string, string> byBoard = _data.CollectionByBoard ??= new();
            bool changes = string.IsNullOrWhiteSpace(localId)
                ? byBoard.Remove(boardKey)
                : !byBoard.TryGetValue(boardKey, out string? was) || !string.Equals(was, localId, StringComparison.Ordinal);

            if (!string.IsNullOrWhiteSpace(localId))
            {
                byBoard[boardKey] = localId;
            }

            if (changes)
            {
                Save();
            }
        }

        public static bool SchematicsLabelBoard
        {
            get => _data.SchematicsLabelBoard;
            set { _data.SchematicsLabelBoard = value; Save(); }
        }

        public static bool SchematicsLabelTechnical
        {
            get => _data.SchematicsLabelTechnical;
            set { _data.SchematicsLabelTechnical = value; Save(); }
        }

        public static bool SchematicsLabelFriendly
        {
            get => _data.SchematicsLabelFriendly;
            set { _data.SchematicsLabelFriendly = value; Save(); }
        }

        public static bool SchematicsLabelSelectedOnly
        {
            get => _data.SchematicsLabelSelectedOnly;
            set { _data.SchematicsLabelSelectedOnly = value; Save(); }
        }

        // ###########################################################################################
        // Returns whether selected-component trace preview is enabled globally.
        // ###########################################################################################
        public static bool SchematicsShowTracesOnSelectedComponent
        {
            get => _data.SchematicsShowTracesOnSelectedComponent;
            set
            {
                if (_data.SchematicsShowTracesOnSelectedComponent == value)
                    return;

                _data.SchematicsShowTracesOnSelectedComponent = value;
                Logger.Info($"Setting changed: [SchematicsShowTracesOnSelectedComponent] [{value}]");
                Save();
            }
        }
               

        // Window placement — read-only; written atomically via SaveWindowPlacement
        public static bool HasWindowPlacement => _data.HasWindowPlacement;
        public static string WindowState => _data.WindowState;
        public static double WindowWidth => _data.WindowWidth;
        public static double WindowHeight => _data.WindowHeight;
        public static int WindowX => _data.WindowX;
        public static int WindowY => _data.WindowY;
        public static int WindowScreenX => _data.WindowScreenX;
        public static int WindowScreenY => _data.WindowScreenY;
        public static int WindowScreenWidth => _data.WindowScreenWidth;
        public static int WindowScreenHeight => _data.WindowScreenHeight;
        public static double WindowScreenScaling => _data.WindowScreenScaling;

        // Component info window layout — read-only; written atomically via SaveComponentInfoWindowLayout
        public static bool HasComponentInfoWindowLayout => _data.HasComponentInfoWindowLayout;
        public static string ComponentInfoWindowState => _data.ComponentInfoWindowState;
        public static double ComponentInfoWindowWidth => _data.ComponentInfoWindowWidth;
        public static double ComponentInfoWindowHeight => _data.ComponentInfoWindowHeight;
        public static double ComponentInfoWindowLeftColumnRatio => _data.ComponentInfoWindowLeftColumnRatio;
        public static double ComponentInfoWindowThumbnailRowHeight => _data.ComponentInfoWindowThumbnailRowHeight;
        public static int ComponentInfoWindowX => _data.ComponentInfoWindowX;
        public static int ComponentInfoWindowY => _data.ComponentInfoWindowY;

        public static string ComponentInfoScrollAction
        {
            get => _data.ComponentInfoScrollAction;
            set
            {
                _data.ComponentInfoScrollAction = value;
                Logger.Info($"Setting changed: [ComponentInfoScrollAction] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Saves component info window layout values atomically in a single disk write.
        // ###########################################################################################
        public static void SaveComponentInfoWindowLayout(string state, double width, double height, double leftColumnRatio, double thumbnailRowHeight, int x, int y)
        {
            _data.HasComponentInfoWindowLayout = true;
            _data.ComponentInfoWindowState = state;
            _data.ComponentInfoWindowWidth = width;
            _data.ComponentInfoWindowHeight = height;
            _data.ComponentInfoWindowLeftColumnRatio = leftColumnRatio;
            _data.ComponentInfoWindowThumbnailRowHeight = thumbnailRowHeight;
            _data.ComponentInfoWindowX = x;
            _data.ComponentInfoWindowY = y;
            Logger.Info($"Setting changed: [ComponentInfoWindowLayout] [{state}] [{width:F0}x{height:F0}] [LeftRatio: {leftColumnRatio:F3}] [ThumbnailHeight: {thumbnailRowHeight:F1}] [Position: {x},{y}]");
            Save();
        }

        // ###########################################################################################
        // "Capture from oscilloscope pin-by-pin"'s window - its state and its Normal size and position, null while never saved
        // (BaselineCaptureWindow, handed in by TabDrafts.Initialize, so a test's window touches no settings).
        // ###########################################################################################
        public static WindowPlace? BaselineCaptureWindowPlace =>
            _data.HasBaselineCaptureWindowLayout
                ? new WindowPlace(
                    _data.BaselineCaptureWindowState,
                    _data.BaselineCaptureWindowWidth,
                    _data.BaselineCaptureWindowHeight,
                    _data.BaselineCaptureWindowX,
                    _data.BaselineCaptureWindowY)
                : null;

        public static void SaveBaselineCaptureWindowPlace(WindowPlace place)
        {
            ArgumentNullException.ThrowIfNull(place);

            _data.HasBaselineCaptureWindowLayout = true;
            _data.BaselineCaptureWindowState = place.State;
            _data.BaselineCaptureWindowWidth = place.Width;
            _data.BaselineCaptureWindowHeight = place.Height;
            _data.BaselineCaptureWindowX = place.X;
            _data.BaselineCaptureWindowY = place.Y;
            Logger.Info($"Setting changed: [BaselineCaptureWindowLayout] [{place.State}] [{place.Width:F0}x{place.Height:F0}] [Position: {place.X},{place.Y}]");
            Save();
        }

        // Its automatic run's own window, as it (BaselineRunWindow).
        public static WindowPlace? BaselineRunWindowPlace =>
            _data.HasBaselineRunWindowLayout
                ? new WindowPlace(
                    _data.BaselineRunWindowState,
                    _data.BaselineRunWindowWidth,
                    _data.BaselineRunWindowHeight,
                    _data.BaselineRunWindowX,
                    _data.BaselineRunWindowY)
                : null;

        public static void SaveBaselineRunWindowPlace(WindowPlace place)
        {
            ArgumentNullException.ThrowIfNull(place);

            _data.HasBaselineRunWindowLayout = true;
            _data.BaselineRunWindowState = place.State;
            _data.BaselineRunWindowWidth = place.Width;
            _data.BaselineRunWindowHeight = place.Height;
            _data.BaselineRunWindowX = place.X;
            _data.BaselineRunWindowY = place.Y;
            Logger.Info($"Setting changed: [BaselineRunWindowLayout] [{place.State}] [{place.Width:F0}x{place.Height:F0}] [Position: {place.X},{place.Y}]");
            Save();
        }

        // ###########################################################################################
        // A collection's window - its state and its Normal size and position, null while never saved (CollectionWindow, handed in by
        // Main.CollectionWindowHost, so a test's window touches no settings).
        // ###########################################################################################
        public static WindowPlace? CollectionWindowPlace =>
            _data.HasCollectionWindowLayout
                ? new WindowPlace(
                    _data.CollectionWindowState,
                    _data.CollectionWindowWidth,
                    _data.CollectionWindowHeight,
                    _data.CollectionWindowX,
                    _data.CollectionWindowY)
                : null;

        // ###########################################################################################
        // The format a collection window's "Copy link" writes the link in - the one picked last, so one click repeats it (owner
        // decision, 2026-11-28). Handed in by Main.CollectionWindowHost, so a test's window touches no settings.
        // ###########################################################################################
        public static CollectionLinkFormat CollectionLinkFormat => CollectionLinkFormats.Parse(_data.CollectionLinkFormat);

        public static void SetCollectionLinkFormat(CollectionLinkFormat format)
        {
            string name = format.ToString();

            if (string.Equals(_data.CollectionLinkFormat, name, StringComparison.Ordinal))
                return;

            _data.CollectionLinkFormat = name;
            Logger.Info($"Setting changed: [CollectionLinkFormat] [{name}]");
            Save();
        }

        // ###########################################################################################
        // What "Capture as" captures into a collection - the oscilloscope's memory, or its screen - in the virtual oscilloscope
        // "Capture into collection" opens (CollectionCaptureHost.CaptureDeep; the component info window's own "Capture as" until
        // 2026-12-06).
        // ###########################################################################################
        public static bool CollectionDeepCapture => _data.CollectionDeepCapture;

        public static void SetCollectionDeepCapture(bool deep)
        {
            if (_data.CollectionDeepCapture == deep)
                return;

            _data.CollectionDeepCapture = deep;
            Logger.Info($"Setting changed: [CollectionDeepCapture] [{deep}]");
            Save();
        }

        // ###########################################################################################
        // "Say the pins out loud" in "Capture from oscilloscope pin-by-pin" (CaptureVoice): a round says the next pin to probe, "Redo" and
        // the pin when the same pin is to be probed again, and "Done" - unchecked, it beeps as it did (owner request, 2026-12-08: "do keep
        // those tones still, as I may want a switch between the two options").
        // ###########################################################################################
        public static bool CaptureSaysPins
        {
            get => _data.CaptureSaysPins;
            set
            {
                if (_data.CaptureSaysPins == value)
                    return;

                _data.CaptureSaysPins = value;
                Logger.Info($"Setting changed: [CaptureSaysPins] [{value}]");
                Save();
            }
        }

        // The window a collection's deep capture is replayed in, as a collection's own.
        public static WindowPlace? CollectionReplayWindowPlace =>
            _data.HasCollectionReplayWindowLayout
                ? new WindowPlace(
                    _data.CollectionReplayWindowState,
                    _data.CollectionReplayWindowWidth,
                    _data.CollectionReplayWindowHeight,
                    _data.CollectionReplayWindowX,
                    _data.CollectionReplayWindowY)
                : null;

        public static void SaveCollectionReplayWindowPlace(WindowPlace place)
        {
            ArgumentNullException.ThrowIfNull(place);

            _data.HasCollectionReplayWindowLayout = true;
            _data.CollectionReplayWindowState = place.State;
            _data.CollectionReplayWindowWidth = place.Width;
            _data.CollectionReplayWindowHeight = place.Height;
            _data.CollectionReplayWindowX = place.X;
            _data.CollectionReplayWindowY = place.Y;
            Logger.Info($"Setting changed: [CollectionReplayWindowLayout] [{place.State}] [{place.Width:F0}x{place.Height:F0}] [Position: {place.X},{place.Y}]");
            Save();
        }

        public static void SaveCollectionWindowPlace(WindowPlace place)
        {
            ArgumentNullException.ThrowIfNull(place);

            _data.HasCollectionWindowLayout = true;
            _data.CollectionWindowState = place.State;
            _data.CollectionWindowWidth = place.Width;
            _data.CollectionWindowHeight = place.Height;
            _data.CollectionWindowX = place.X;
            _data.CollectionWindowY = place.Y;
            Logger.Info($"Setting changed: [CollectionWindowLayout] [{place.State}] [{place.Width:F0}x{place.Height:F0}] [Position: {place.X},{place.Y}]");
            Save();
        }

        // Worklog entry window layout - read-only; written atomically via SaveWorklogEntryWindowLayout.
        // The splitter is stored as the left column's SHARE of the two content columns rather than a
        // pixel width, so reopening at a different window size keeps the same proportions instead of
        // leaving one side squeezed. 0.6 is the 3*:2* the XAML declares.
        public static bool HasWorklogEntryWindowLayout => _data.HasWorklogEntryWindowLayout;
        public static string WorklogEntryWindowState => _data.WorklogEntryWindowState;
        public static double WorklogEntryWindowWidth => _data.WorklogEntryWindowWidth;
        public static double WorklogEntryWindowHeight => _data.WorklogEntryWindowHeight;
        public static int WorklogEntryWindowX => _data.WorklogEntryWindowX;
        public static int WorklogEntryWindowY => _data.WorklogEntryWindowY;
        public static int WorklogEntryWindowScreenX => _data.WorklogEntryWindowScreenX;
        public static int WorklogEntryWindowScreenY => _data.WorklogEntryWindowScreenY;
        public static double WorklogEntryWindowLeftColumnRatio => _data.WorklogEntryWindowLeftColumnRatio;

        // ###########################################################################################
        // Saves the worklog entry editor's window placement atomically in a single disk write.
        //
        // Width/height/x/y are always the NORMAL (non-maximized) values - see the caller. Storing a
        // maximized window's bounds here would mean un-maximizing it later restored it to full
        // screen size, with no memory of the size the user actually chose.
        //
        // screenX/screenY are the top-left of whichever screen the window is CURRENTLY on, tracked
        // independently of x/y - see WorklogEntryWindowScreenX's own comment for why a maximized
        // window needs this separately from its Normal-state restore position.
        // ###########################################################################################
        public static void SaveWorklogEntryWindowLayout(
            string state, double width, double height, int x, int y, int screenX, int screenY, double leftColumnRatio)
        {
            _data.HasWorklogEntryWindowLayout = true;
            _data.WorklogEntryWindowState = state;
            _data.WorklogEntryWindowWidth = width;
            _data.WorklogEntryWindowHeight = height;
            _data.WorklogEntryWindowX = x;
            _data.WorklogEntryWindowY = y;
            _data.WorklogEntryWindowScreenX = screenX;
            _data.WorklogEntryWindowScreenY = screenY;
            _data.WorklogEntryWindowLeftColumnRatio = leftColumnRatio;
            Logger.Info($"Setting changed: [WorklogEntryWindowLayout] [{state}] [{width:F0}x{height:F0}] [Position: {x},{y}] [Screen: {screenX},{screenY}] [LeftRatio: {leftColumnRatio:F3}]");
            Save();
        }

        // Detached schematics-thumbnails window layout — read-only; written atomically via
        // SaveSchematicsThumbnailsWindowLayout.
        public static bool HasSchematicsThumbnailsWindowLayout => _data.HasSchematicsThumbnailsWindowLayout;
        public static string SchematicsThumbnailsWindowState => _data.SchematicsThumbnailsWindowState;
        public static double SchematicsThumbnailsWindowWidth => _data.SchematicsThumbnailsWindowWidth;
        public static double SchematicsThumbnailsWindowHeight => _data.SchematicsThumbnailsWindowHeight;
        public static int SchematicsThumbnailsWindowX => _data.SchematicsThumbnailsWindowX;
        public static int SchematicsThumbnailsWindowY => _data.SchematicsThumbnailsWindowY;

        // ###########################################################################################
        // Saves the detached schematics-thumbnails window's placement atomically in a single disk write.
        // ###########################################################################################
        public static void SaveSchematicsThumbnailsWindowLayout(string state, double width, double height, int x, int y)
        {
            _data.HasSchematicsThumbnailsWindowLayout = true;
            _data.SchematicsThumbnailsWindowState = state;
            _data.SchematicsThumbnailsWindowWidth = width;
            _data.SchematicsThumbnailsWindowHeight = height;
            _data.SchematicsThumbnailsWindowX = x;
            _data.SchematicsThumbnailsWindowY = y;
            Logger.Info($"Setting changed: [SchematicsThumbnailsWindowLayout] [{state}] [{width:F0}x{height:F0}] [Position: {x},{y}]");
            Save();
        }

        // ###########################################################################################
        // Returns the given board's remembered thumbnail-window state, or null when this board has
        // never had one saved - the caller's cue to start it embedded (see
        // TabSchematics.ThumbnailsDetach.cs / Main.ApplyThumbnailsDetachedState, which only consult
        // this while RememberThumbnailWindowSettingsPerBoard is on).
        // ###########################################################################################
        public static ThumbnailWindowBoardSettings? GetThumbnailWindowSettingsForBoard(string boardKey)
            => _data.ThumbnailWindowSettingsByBoard.TryGetValue(boardKey, out var settings) ? settings : null;

        // ###########################################################################################
        // Persists whether the given board's thumbnails are currently detached to their own window,
        // without touching any window layout already saved for it (a board can be switched to
        // detached mode before its window has ever been moved/resized away from the default).
        // ###########################################################################################
        public static void SetThumbnailWindowDetachedForBoard(string boardKey, bool isDetached)
        {
            if (!_data.ThumbnailWindowSettingsByBoard.TryGetValue(boardKey, out var settings))
            {
                settings = new ThumbnailWindowBoardSettings();
                _data.ThumbnailWindowSettingsByBoard[boardKey] = settings;
            }

            settings.IsDetached = isDetached;
            Logger.Info($"Setting changed: [ThumbnailWindowDetached] [{boardKey}] [{isDetached}]");
            Save();
        }

        // ###########################################################################################
        // Saves the given board's detached-thumbnails window placement atomically in a single disk
        // write, the per-board twin of SaveSchematicsThumbnailsWindowLayout above.
        // ###########################################################################################
        public static void SaveThumbnailWindowLayoutForBoard(
            string boardKey, string state, double width, double height, int x, int y)
        {
            if (!_data.ThumbnailWindowSettingsByBoard.TryGetValue(boardKey, out var settings))
            {
                settings = new ThumbnailWindowBoardSettings();
                _data.ThumbnailWindowSettingsByBoard[boardKey] = settings;
            }

            settings.HasWindowLayout = true;
            settings.WindowState = state;
            settings.WindowWidth = width;
            settings.WindowHeight = height;
            settings.WindowX = x;
            settings.WindowY = y;
            Logger.Info($"Setting changed: [ThumbnailWindowLayout] [{boardKey}] [{state}] [{width:F0}x{height:F0}] [Position: {x},{y}]");
            Save();
        }

        // ###########################################################################################
        // Returns true when the given board already has a persisted schematics splitter ratio.
        // ###########################################################################################
        public static bool HasSchematicsSplitterRatio(string boardKey)
            => !string.IsNullOrWhiteSpace(boardKey) &&
               _data.SchematicsSplitterRatios.ContainsKey(boardKey);

        // ###########################################################################################
        // Returns the saved schematics splitter ratio for the given board key.
        // Defaults to 0.5 (equal split) for legacy callers when no saved value exists.
        // ###########################################################################################
        public static double GetSchematicsSplitterRatio(string boardKey)
            => _data.SchematicsSplitterRatios.TryGetValue(boardKey, out var ratio) ? ratio : 0.5;

        // ###########################################################################################
        // Persists the schematics splitter ratio for the given board key.
        // ###########################################################################################
        public static void SetSchematicsSplitterRatio(string boardKey, double ratio)
        {
            _data.SchematicsSplitterRatios[boardKey] = ratio;
            Logger.Info($"Setting changed: [SchematicsSplitterRatio] [{boardKey}] [{ratio:F3}]");
            Save();
        }

        // ###########################################################################################
        // Returns the saved selected categories for the given board key.
        // Returns null when no selection has been saved yet (caller should default to all selected).
        // ###########################################################################################
        public static List<string>? GetSelectedCategories(string boardKey)
            => _data.SelectedCategoriesByBoard.TryGetValue(boardKey, out var categories) ? categories : null;

        // ###########################################################################################
        // Persists the selected category list for the given board key.
        // ###########################################################################################
        public static void SetSelectedCategories(string boardKey, List<string> categories, IEnumerable<string>? seen = null)
        {
            _data.SelectedCategoriesByBoard[boardKey] = categories;

            if (seen is not null)
            {
                _data.SeenCategoriesByBoard[boardKey] = seen.ToList();
            }

            Logger.Info($"Setting changed: [SelectedCategories] [{boardKey}] [{categories.Count} selected]");
            Save();
        }

        // ###########################################################################################
        // The categories the board had when its filter was last chosen - null for a filter saved before
        // this was kept (SavedCategoryFilter).
        // ###########################################################################################
        public static List<string>? GetSeenCategories(string boardKey)
            => _data.SeenCategoriesByBoard.TryGetValue(boardKey, out var categories) ? categories : null;

        public static void SetSeenCategories(string boardKey, IEnumerable<string> categories)
        {
            _data.SeenCategoriesByBoard[boardKey] = categories.ToList();
            Save();
        }

        // ###########################################################################################
        // A category's components moved under another on "Board: Categories": shown before, they stay
        // shown, even under a category the filter had unticked (code review, 2026-11-01). The old name
        // stays listed, which harms nothing and lets an Undo find it ticked.
        // ###########################################################################################
        internal static void FollowCategoryMove(string boardKey, string from, string to)
        {
            if (_data.SelectedCategoriesByBoard.TryGetValue(boardKey, out List<string>? selected) &&
                selected.Contains(from, StringComparer.OrdinalIgnoreCase) &&
                !selected.Contains(to, StringComparer.OrdinalIgnoreCase))
            {
                selected.Add(to);
                Logger.Info($"Setting changed: [SelectedCategories] [{boardKey}] [{from}] moved to [{to}]");
                Save();
            }
        }

        // ###########################################################################################
        // The workbook the user explicitly "activated" from the Workbooks tab for the given board -
        // the one the worklog bar shows, "Show worklogs" draws, and "Add worklog" writes new entries
        // into, in place of the board's newest workbook.
        //
        // Returns null when nothing has been activated (the common case: most boards are worked on
        // one workbook at a time, and the newest-workbook fallback in Main.RefreshWorklogBar already
        // covers that). The caller is responsible for checking the id still names a real workbook on
        // this board - a workbook can be deleted from disk by hand, and this dictionary is not told.
        // ###########################################################################################
        public static int? GetActiveWorkbookId(string boardKey)
            => _data.ActiveWorkbookIdByBoard.TryGetValue(boardKey, out var id) ? id : null;

        // ###########################################################################################
        // Persists the activated workbook id for the given board key.
        // ###########################################################################################
        public static void SetActiveWorkbookId(string boardKey, int workbookId)
        {
            _data.ActiveWorkbookIdByBoard[boardKey] = workbookId;
            Logger.Info($"Setting changed: [ActiveWorkbookId] [{boardKey}] [#{workbookId}]");
            Save();
        }

        // ###########################################################################################
        // Saves all window placement values atomically in a single disk write.
        // ###########################################################################################
        public static void SaveWindowPlacement(string state, double width, double height, int x, int y, int screenX, int screenY, int screenWidth, int screenHeight, double screenScaling)
        {
            _data.HasWindowPlacement = true;
            _data.WindowState = state;
            _data.WindowWidth = width;
            _data.WindowHeight = height;
            _data.WindowX = x;
            _data.WindowY = y;
            _data.WindowScreenX = screenX;
            _data.WindowScreenY = screenY;
            _data.WindowScreenWidth = screenWidth;
            _data.WindowScreenHeight = screenHeight;
            _data.WindowScreenScaling = screenScaling;
            Logger.Info($"Setting changed: [WindowPlacement] [{state}] [{width:F0}x{height:F0}] [Pos: {x},{y}] [Screen: {screenX},{screenY} {screenWidth}x{screenHeight} @{screenScaling:F2}x]");
            Save();
        }

        // ###########################################################################################
        // Resolves the settings file path in the user's AppData folder and loads persisted values.
        // Falls back to defaults silently on any failure.
        // ###########################################################################################
        public static void Load()
        {
            try
            {
                var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var directory = Path.Combine(appData, AppConfig.AppFolderName);
                Directory.CreateDirectory(directory);
                LoadFrom(Path.Combine(directory, AppConfig.SettingsFileName));
            }
            catch (Exception ex)
            {
                Logger.Warning($"Failed to load settings: [{ex.Message}] - using defaults");
            }
        }

        // ###########################################################################################
        // What the last load found wrong with the settings file - null when it was read, or there
        // was none. Main says so on a notice card (Main.SettingsNotice.cs).
        // ###########################################################################################
        public static UnreadableSettingsFile? UnreadableSettings { get; private set; }

        // How the load reads the file and moves an unreadable one aside. Tests replace them to make
        // a read or a move fail, which no file can be made to do on every platform; they put them back.
        internal static Func<string, string> ReadSettingsText { get; set; } = File.ReadAllText;
        internal static Action<string, string> MoveSettingsFile { get; set; } = (from, to) => File.Move(from, to);

        // ###########################################################################################
        // Loads persisted values from an explicit settings file and makes that file the save target.
        // Load() resolves the real AppData location and calls this; splitting the two keeps the
        // "where do settings live" decision out of the load logic, and lets the test suite point at
        // a temporary file instead of the user's real settings.
        //
        // *** AN UNREADABLE FILE IS KEPT, NEVER WRITTEN OVER (code review, 2026-10-13). *** Any
        // failure used to mean "defaults", silently - and the first setting changed after that (the
        // board shown at launch is one) saved the defaults over the file, so one bad byte cost every
        // preference for good. Now a file that cannot be parsed is moved aside as
        // "<name>.corrupt-<yyyyMMdd-HHmmss>" and CRT starts on defaults; a file that cannot be READ
        // (locked, no permission), or cannot be moved aside, is left where it is and nothing is
        // saved this session. Either way UnreadableSettings says so, for the notice card.
        // ###########################################################################################
        internal static void LoadFrom(string settingsFilePath)
        {
            // What waits for the file loaded before is written to it first - never after, nor into this one.
            // And the file read is what the next save compares with, never what was written before it.
            UserSettings.Flush();
            UserSettings.Writer.ForgetWhatWasWritten();

            try
            {
                _settingsFilePath = settingsFilePath;
                UnreadableSettings = null;
                _usageStatisticsOffMarked = UserSettings.IsUsageStatisticsOffMarked();

                // Get and log system information completely independently of the configuration state
                var os = RuntimeInformation.OSDescription;
                var osHighLevel = RuntimeInformation.IsOSPlatform(OSPlatform.Windows) ? "Windows"
                    : RuntimeInformation.IsOSPlatform(OSPlatform.OSX) ? "macOS"
                    : RuntimeInformation.IsOSPlatform(OSPlatform.Linux) ? "Linux"
                    : RuntimeInformation.IsOSPlatform(OSPlatform.FreeBSD) ? "FreeBSD"
                    : "Unknown";

                var archDescription = RuntimeInformation.ProcessArchitecture switch
                {
                    Architecture.X64 => "64-bit",
                    Architecture.X86 => "32-bit",
                    Architecture.Arm64 => "ARM 64-bit",
                    Architecture.Arm => "ARM 32-bit",
                    var a => a.ToString()
                };

                Logger.Info($"System information:");
                Logger.Info($"    Operating system is [{osHighLevel}] version [{os}]");
                Logger.Info($"    CPU architecture is [{archDescription}]");
                Logger.Info($"    Using self-contained .NET Runtime [{RuntimeInformation.FrameworkDescription}]");

                // What a problem report needs besides (owner request, 2026-11-07: "please add more details, which could be
                // relevant to know when a user has any errors or issues"): how numbers are written here - a "0,3" read as
                // three was one - the machine's size, where CRT runs from and was started with, and the service it
                // contributes to.
                var culture = System.Globalization.CultureInfo.CurrentCulture;
                Logger.Info($"    Language and number format [{culture.Name}] - decimal separator [{culture.NumberFormat.NumberDecimalSeparator}], user interface [{System.Globalization.CultureInfo.CurrentUICulture.Name}]");
                Logger.Info($"    Processors [{Environment.ProcessorCount}], memory available to CRT [{GC.GetGCMemoryInfo().TotalAvailableMemoryBytes / (1024 * 1024)} MB]");
                Logger.Info($"    Program folder [{AppContext.BaseDirectory}]");
                Logger.Info($"    Started with [{string.Join(" ", Environment.GetCommandLineArgs().Skip(1))}]");
                Logger.Info($"    Settings file [{_settingsFilePath}]");
                Logger.Info($"    Contribution service [{CRT.AppConfig.ContributionServerRootUrl}]{(CRT.AppConfig.UsesTestServer ? " - the test instance" : string.Empty)}");

                // Now evaluate settings
                if (!File.Exists(_settingsFilePath))
                {
                    // The defaults written at once, so the file is there from the first launch - as it was while the
                    // "User preference" theme's colors were seeded into it (they went on 2026-11-17).
                    Logger.Info("Configuration file not found - using defaults");
                    Save();
                    return;
                }

                var loaded = UserSettings.ReadSettingsFileOrSetItAside(_settingsFilePath);
                if (loaded == null)
                {
                    UserSettings.StartOnDefaultsAfterUnreadableFile();
                    return;
                }

                _data = loaded;

                NormalizeCatalogueKeySets();
                MigrateLegacyDetailedLogSettings();

                SyncDetailedLogLinkedSettings();

                Logger.Info("Settings loaded:");
                Logger.Info($"    Configuration:");
                Logger.Info($"        [Theme] [{ThemeVariant}]");
                Logger.Info($"        [OpenMultiplePopups] [{MultipleInstancesForComponentPopup}]");
                Logger.Info($"        [DetachSchematicsThumbnails] [{DetachSchematicsThumbnails}]");
                Logger.Info($"        [RememberThumbnailWindowSettingsPerBoard] [{RememberThumbnailWindowSettingsPerBoard}]");
                Logger.Info($"        [EnableNetworkConnectedOscilloscopeTab] [{EnableNetworkConnectedOscilloscopeTab}]");
                Logger.Info($"        [EnableMiniproExperimentalMode] [{EnableMiniproExperimentalMode}]");
                Logger.Info($"        [EnableWorklog] [{EnableWorklog}]");
                Logger.Info($"        [EnableMaintainerTab] [{EnableMaintainerTab}]");
                Logger.Info($"        [ShowMaintainerTabOnlyWhenWorkWaiting] [{ShowMaintainerTabOnlyWhenWorkWaiting}]");
                Logger.Info($"        [WorkbooksScope] [{WorkbooksScope}]");
                Logger.Info($"        [DeviceSorting] [{DeviceSorting}]");
                Logger.Info($"        [WorklogCurrencyCode] [{WorklogCurrencyCode}]");
                Logger.Info($"        [WorklogCommentsSortNewestFirst] [{WorklogCommentsSortNewestFirst}]");
                Logger.Info($"        [WorklogWorkDoneSortNewestFirst] [{WorklogWorkDoneSortNewestFirst}]");
                Logger.Info($"        [WorklogShowEntriesChecked] [{WorklogShowEntriesChecked}]");
                Logger.Info($"        [WorklogBarDeviceId] [{(WorklogBarDeviceId is { } barDevice ? $"#{barDevice}" : "all devices")}]");
                Logger.Info($"        [CheckDataOnLaunch] [{CheckDataOnLaunch}]");
                Logger.Info($"        [DownloadDataFromTestSource] [{DownloadDataFromTestSource}]");
                Logger.Info($"        [AllowDeletionOfOrphanAndNonUsedFiles] [{AllowDeletionOfOrphanAndNonUsedFiles}]");
                Logger.Info($"        [DownloadOscilloscopeRecordings] [{DownloadOscilloscopeRecordings}]");
                Logger.Info($"        [CheckVersionOnLaunch] [{CheckVersionOnLaunch}]");
                Logger.Info($"        [SendUsageStatistics] [{SendUsageStatistics}]");
                Logger.Info($"        [LastCheckInDay] [{LastCheckInDay ?? "never"}]{(CheckInsGoToTestServer ? " - the test server's" : string.Empty)}");
                Logger.Info($"        [CheckInDayNumberDay] [{KeptDayNumber.Day ?? "none"}]");
                Logger.Info($"        [AllowBetaNotification] [{ShowDevelopmentVersionNotification}]");
                Logger.Info($"        [AllowAlphaVersionNotification] [{AllowAlphaVersionNotification}]");
                Logger.Info($"    Various other settings:");
                Logger.Info($"        [BlinkSelected] [{BlinkSelected}]");
                Logger.Info($"        [ComponentInfoWindowLayout] [{_data.ComponentInfoWindowState}] [{_data.ComponentInfoWindowWidth:F0}x{_data.ComponentInfoWindowHeight:F0}] [LeftRatio: {_data.ComponentInfoWindowLeftColumnRatio:F3}] [ThumbnailHeight: {_data.ComponentInfoWindowThumbnailRowHeight:F1}] [Position: {_data.ComponentInfoWindowX},{_data.ComponentInfoWindowY}]");
                Logger.Info($"        [DetachPinoutInComponentPopup] [{DetachPinoutInComponentPopup}]");
                Logger.Info($"        [PinoutWindowPlace] [Position: {_data.PinoutWindowX},{_data.PinoutWindowY}]");
                Logger.Info($"        [BaselineCaptureWindowLayout] [{_data.BaselineCaptureWindowState}] [{_data.BaselineCaptureWindowWidth:F0}x{_data.BaselineCaptureWindowHeight:F0}] [Position: {_data.BaselineCaptureWindowX},{_data.BaselineCaptureWindowY}]");
                Logger.Info($"        [CollectionDeepCapture] [{_data.CollectionDeepCapture}]");
                Logger.Info($"        [CaptureSaysPins] [{_data.CaptureSaysPins}]");
                Logger.Info($"        [CollectionReplayWindowLayout] [{_data.CollectionReplayWindowState}] [{_data.CollectionReplayWindowWidth:F0}x{_data.CollectionReplayWindowHeight:F0}] [Position: {_data.CollectionReplayWindowX},{_data.CollectionReplayWindowY}]");
                Logger.Info($"        [BaselineRunWindowLayout] [{_data.BaselineRunWindowState}] [{_data.BaselineRunWindowWidth:F0}x{_data.BaselineRunWindowHeight:F0}] [Position: {_data.BaselineRunWindowX},{_data.BaselineRunWindowY}]");
                Logger.Info($"        [CollectionWindowLayout] [{_data.CollectionWindowState}] [{_data.CollectionWindowWidth:F0}x{_data.CollectionWindowHeight:F0}] [Position: {_data.CollectionWindowX},{_data.CollectionWindowY}]");
                Logger.Info($"        [SchematicsThumbnailsWindowLayout] [{_data.SchematicsThumbnailsWindowState}] [{_data.SchematicsThumbnailsWindowWidth:F0}x{_data.SchematicsThumbnailsWindowHeight:F0}] [Position: {_data.SchematicsThumbnailsWindowX},{_data.SchematicsThumbnailsWindowY}]");
                Logger.Info($"        [ComponentInfoScrollAction] [{ComponentInfoScrollAction}]");
                Logger.Info($"        [ContactEmail] [{(string.IsNullOrWhiteSpace(ContactEmail) ? "empty" : "set")}]");
                Logger.Info($"        [InteractiveCadTraceHoverMode] [{InteractiveCadTraceHoverMode}]");
                Logger.Info($"        [LeftPanelWidth] [{_data.LeftPanelWidth:F1}]");
                Logger.Info($"        [WorkbooksLeftPanelWidth] [{_data.WorkbooksLeftPanelWidth:F1}]");
                Logger.Info($"        [WorkbooksEntryListWidth] [{_data.WorkbooksEntryListWidth:F1}]");
                Logger.Info($"        [WorkbooksSummaryExpanded] [{_data.WorkbooksSummaryExpanded}]");
                Logger.Info($"        [Region] [{Region}]");
                Logger.Info($"        [SchematicsLabelsPanelExpanded] [{SchematicsLabelsPanelExpanded}]");
                Logger.Info($"        [SchematicsBoardSettingsPanelExpanded] [{SchematicsBoardSettingsPanelExpanded}]");
                Logger.Info($"        [SchematicsGlobalSettingsPanelExpanded] [{SchematicsGlobalSettingsPanelExpanded}]");
                Logger.Info($"        [SchematicsPanHintSeen] [{SchematicsPanHintSeen}]");
                Logger.Info($"        [IntroductionToursSeen] [{string.Join(", ", (_data.IntroductionToursSeen ?? new()).Select(seen => $"{seen.Key} {seen.Value}"))}]");
                Logger.Info($"        [IntroductionTourStepsLeftOut] [{string.Join(", ", (_data.IntroductionTourStepsLeftOut ?? new()).Select(left => $"{left.Key} {left.Value?.Count ?? 0}"))}]");
                Logger.Info($"        [SchematicsShowTracesOnComponentSelect] [{SchematicsShowTracesOnComponentSelect}]");
                Logger.Info($"        [SchematicsNetConnectionsPanelExpanded] [{SchematicsNetConnectionsPanelExpanded}]");
                Logger.Info($"        [SchematicsImportantSignalsPanelExpanded] [{SchematicsImportantSignalsPanelExpanded}]");
                Logger.Info($"        [SchematicsLabelBoard] [{SchematicsLabelBoard}]");
                Logger.Info($"        [SchematicsLabelTechnical] [{SchematicsLabelTechnical}]");
                Logger.Info($"        [SchematicsLabelFriendly] [{SchematicsLabelFriendly}]");
                Logger.Info($"        [SchematicsLabelSelectedOnly] [{SchematicsLabelSelectedOnly}]");
                Logger.Info($"        [SchematicsShowTracesOnSelectedComponent] [{SchematicsShowTracesOnSelectedComponent}]");
                Logger.Info($"        [SchematicsNumberPinsHoldingShift] [{SchematicsNumberPinsHoldingShift}]");
                Logger.Info($"        [SchematicsShowPinDirection] [{SchematicsShowPinDirection}]");
                Logger.Info($"        [WindowPlacement] [{_data.WindowState}] [{_data.WindowWidth:F0}x{_data.WindowHeight:F0}]");
                Logger.Info($"    Various hardware/board specific settings:");
                Logger.Info($"        [LastBoardByHardware] [{_data.LastBoardByHardware.Count} entries]");
                Logger.Info($"        [LastHardware] [{_data.LastHardware}]");
                Logger.Info($"        [LastSchematicByBoard] [{_data.LastSchematicByBoard.Count} entries]");
                Logger.Info($"        [SchematicsSplitterRatios] [{_data.SchematicsSplitterRatios.Count} entries]");
                Logger.Info($"        [SelectedCategoriesByBoard] [{_data.SelectedCategoriesByBoard.Count} entries]");
                Logger.Info($"        [ActiveWorkbookIdByBoard] [{_data.ActiveWorkbookIdByBoard.Count} entries]");
                Logger.Info($"        [CatalogueUncheckedKeys] [{_data.CatalogueUncheckedKeys.Count} entries]");
                Logger.Info($"        [CatalogueCollapsedKeys] [{_data.CatalogueCollapsedKeys.Count} entries]");
                Logger.Info($"        [ThumbnailWindowSettingsByBoard] [{_data.ThumbnailWindowSettingsByBoard.Count} entries]");
                Logger.Info($"        [OscilloscopeSeriesByVendor] [{_data.LastOscilloscopeSeriesByVendor.Count} entries]");
                Logger.Info($"        [OscilloscopeVendor] [{_data.LastOscilloscopeVendor}]");
                Logger.Info($"        [OscilloscopeHost] [{_data.OscilloscopeHost}]");
                Logger.Info($"        [OscilloscopePort] [{_data.OscilloscopePort}]");
                Logger.Info($"        [OscilloscopeSyncEnabled] [{ComponentInfoOscilloscopeSyncEnabled}]");

                // The "User preference" theme's colors went with it (owner request, 2026-11-17: "the user colors are also
                // somewhere in the user configuration, so should be removed from there also"): a file still holding them is
                // written again at once, without them - nothing here reads them any more.
                if (_loadedRetiredSettings)
                {
                    Save();
                    Logger.Info("The retired [UserThemeColors] were taken out of the settings file");
                }
            }
            catch (Exception ex)
            {
                Logger.Warning($"Failed to load settings: [{ex.Message}] - using defaults");
            }
        }

        // ###########################################################################################
        // The settings file parsed - or null, with UnreadableSettings saying why and what was done.
        // A file that parses to nothing ("null") is as unreadable as broken JSON.
        // ###########################################################################################
        private static UserSettingsData? ReadSettingsFileOrSetItAside(string path)
        {
            string json;

            try
            {
                json = UserSettings.ReadSettingsText(path);
            }
            catch (Exception ex)
            {
                // The file may well be fine - another program holds it, or it may not be read. It is
                // neither moved nor written over: nothing is saved until CRT is started again.
                Logger.Warning($"Settings file could not be read: [{path}] [{ex.Message}] - starting on defaults, and no setting is saved this session");
                _settingsFilePath = string.Empty;
                UnreadableSettings = new UnreadableSettingsFile(path, KeptAs: null);
                return null;
            }

            string reason;

            try
            {
                if (JsonSerializer.Deserialize<UserSettingsData>(json) is { } loaded)
                {
                    _loadedRetiredSettings = UserSettings.HoldsRetiredSettings(json);
                    return loaded;
                }

                reason = "it holds no settings";
            }
            catch (Exception ex)
            {
                reason = ex.Message;
            }

            string? keptAs = UserSettings.SetAsideUnreadableFile(path, DateTime.Now);

            if (keptAs == null)
            {
                // Could not be moved aside: then it must not be written over either.
                Logger.Warning($"Settings file could not be parsed [{reason}] nor moved aside: [{path}] - starting on defaults, and no setting is saved this session");
                _settingsFilePath = string.Empty;
            }
            else
            {
                Logger.Warning($"Settings file could not be parsed [{reason}] - kept as [{keptAs}], starting on defaults");
            }

            UnreadableSettings = new UnreadableSettingsFile(path, keptAs);
            return null;
        }

        // Whether the file last read held settings no CRT of this version stores (the "User preference" theme's colors, gone
        // on 2026-11-17) - then it is written again at once, without them.
        private static bool _loadedRetiredSettings;

        // Read as a document, its top level's names gone through one by one: a file edited by hand may hold a key twice, which
        // the settings' own read takes (the last counts) and a JsonObject refuses - it threw, and the read set the whole file
        // aside as unreadable (code review, 2026-11-18). Whatever else goes wrong, the file holds none: this look is no reason
        // to lose a settings file.
        internal static bool HoldsRetiredSettings(string json)
        {
            try
            {
                using JsonDocument document = JsonDocument.Parse(json);

                return document.RootElement.ValueKind == JsonValueKind.Object &&
                       document.RootElement.EnumerateObject().Any(property =>
                           property.NameEquals("userThemeColors") || property.NameEquals("userThemeDefaultsRevision"));
            }
            catch (Exception)
            {
                return false;
            }
        }

        // ###########################################################################################
        // Moves `path` to "<path>.corrupt-<yyyyMMdd-HHmmss>" ("-2", "-3", ... when that is taken).
        // Returns where it went, or null when it could not be moved (CorruptFileSetAside).
        // ###########################################################################################
        internal static string? SetAsideUnreadableFile(string path, DateTime now) =>
            CorruptFileSetAside.SetAside(path, now, UserSettings.MoveSettingsFile);

        // ###########################################################################################
        // Defaults, after an unreadable file - set up as a missing file's are, and saved only where
        // nothing is now (the bad file was moved aside); with the file left in place there is no save
        // target, so nothing is written.
        // ###########################################################################################
        private static void StartOnDefaultsAfterUnreadableFile()
        {
            _data = new UserSettingsData();
            NormalizeCatalogueKeySets();
            SyncDetailedLogLinkedSettings();
            Save();
        }

        private static readonly JsonSerializerOptions SaveJsonOptions = new() { WriteIndented = true };

        // ###########################################################################################
        // Serializes current settings and writes them to the JSON file. The write goes to a
        // sibling ".tmp" file which is then swapped over the real one (the same pattern
        // OnlineServices.DownloadFileAsync uses): an in-place write truncates first, so a crash,
        // power loss or full disk mid-write would wipe every preference at once and the next
        // launch would silently fall back to defaults. With the swap, a failed save loses only
        // that one save - the previous file stays intact and parseable.
        //
        // *** WRITTEN A MOMENT LATER, OFF THE UI THREAD (2026-11-16, performance walkthrough). *** A board
        // switch saved the settings one to four times, each a whole file written and swapped on the UI
        // thread. The settings are serialized here, as they are now, and written AppConfig.SettingsWriteDelay
        // later on a pool thread - the latest of them, and nothing when it is what was written last
        // (DeferredTextFile). Flush writes what waits at once: every way out calls it (Program.Main, the
        // crash handlers, the update's restart, ProcessExit), and so does loading another file.
        // ###########################################################################################
        // Queues the settings to be written a moment later - false when there is nowhere to write them this session or they could
        // not be serialized, so nothing was queued (UserSettings.CheckInDayNumberForAsync asks; every other caller need not).
        private static bool Save()
        {
            if (string.IsNullOrEmpty(_settingsFilePath))
                return false;

            if (AtomicJsonFile.TrySerialize(_settingsFilePath, _data, SaveJsonOptions, "settings", out string json))
            {
                UserSettings.Writer.Queue(_settingsFilePath, json);
                return true;
            }

            return false;
        }

        // ###########################################################################################
        // Writes the settings waiting to be written, at once - before CRT ends, restarts for an update, or
        // reads another settings file. Never throws: a write that fails is logged as every save's is.
        // ###########################################################################################
        internal static void Flush()
        {
            try
            {
                UserSettings.Writer.Flush();
            }
            catch (Exception ex)
            {
                Logger.Warning($"The settings waiting to be written could not be written - [{ex.Message}]");
            }
        }

        // Whether settings wait to be written - for tests.
        internal static bool IsWritePendingForTests => UserSettings.Writer.IsPending;

        // ###########################################################################################
        // *** THE OTHER SERVICE'S CHECK-IN IS WRITTEN AS THE FILE HOLDS IT (code review, 2026-12-14). *** A release and an alpha
        // or a beta open at the same time each write the whole settings file from what they read at launch - and neither ever
        // changes the other's check-in ("lastCheckInDay", "checkInDayNumber", "checkInDayNumberDay", or their "...Test" twins;
        // see CheckInsGoToTestServer). So every save of one wrote back the other's check-in as it was at its own launch, and the
        // other, started again that day, found no check-in and checked in a second time with a new day number - counted as a
        // second installation. Written a moment later on a pool thread (below), each write takes those three from the file on
        // disk; only the day numbers this copy let go of - usage statistics unchecked here (ForgetEveryDayNumber) - stay let go.
        // Nothing read (no file, one that cannot be read or parsed): the text goes as it is.
        // ###########################################################################################
        private static string WithOtherServicesCheckInOnDisk(string path, string text)
        {
            string onDisk;

            try
            {
                if (!File.Exists(path))
                    return text;

                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                using var reader = new StreamReader(stream);
                onDisk = reader.ReadToEnd();
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Info($"The settings file could not be read for the other service's check-in - written as this copy holds it: [{ex.Message}]");
                return text;
            }

            return UserSettings.WithOtherServicesCheckIn(text, onDisk, UserSettings.CheckInsGoToTestServer);
        }

        // The settings `text` to be written with the other service's check-in as `onDisk` holds it - the same text when nothing
        // differs, so a write that changes nothing stays byte for byte what was serialized.
        internal static string WithOtherServicesCheckIn(string text, string onDisk, bool checkInsGoToTestServer)
        {
            try
            {
                if (JsonNode.Parse(text) is not JsonObject settings || JsonNode.Parse(onDisk) is not JsonObject disk)
                    return text;

                // Unchecked here, this copy let go of every day number, the other service's too, and that is what is written.
                bool lettingGoOfDayNumbers =
                    settings[UserSettingsData.SendUsageStatisticsName] is JsonValue sends && sends.TryGetValue(out bool isSending) && !isSending;

                string suffix = checkInsGoToTestServer ? string.Empty : UserSettingsData.TestServiceSuffix;
                bool changed = false;

                foreach (string name in new[] { UserSettingsData.LastCheckInDayName, UserSettingsData.CheckInDayNumberName, UserSettingsData.CheckInDayNumberDayName })
                {
                    if (lettingGoOfDayNumbers && !string.Equals(name, UserSettingsData.LastCheckInDayName, StringComparison.Ordinal))
                        continue;

                    string key = name + suffix;
                    string? there = UserSettings.StringOf(disk[key]);

                    if (string.Equals(there, UserSettings.StringOf(settings[key]), StringComparison.Ordinal))
                        continue;

                    if (there is null)
                        settings.Remove(key);
                    else
                        settings[key] = there;

                    changed = true;
                }

                return changed ? settings.ToJsonString(UserSettings.SaveJsonOptions) : text;
            }
            catch (JsonException)
            {
                return text;
            }
        }

        // A JSON string's value, or null for anything else.
        private static string? StringOf(JsonNode? node) =>
            node is JsonValue value && value.TryGetValue(out string? text) ? text : null;

        private static readonly DeferredTextFile Writer = UserSettings.NewWriter();

        private static DeferredTextFile NewWriter()
        {
            var writer = new DeferredTextFile(
                AppConfig.SettingsWriteDelay,
                (path, text) => AtomicJsonFile.WriteText(path, UserSettings.WithOtherServicesCheckInOnDisk(path, text), "settings"));

            // Every way out - Velopack's restart and Environment.Exit included.
            AppDomain.CurrentDomain.ProcessExit += (_, _) => UserSettings.Flush();

            return writer;
        }

        // ###########################################################################################
        // WHAT THIS MACHINE REMEMBERS OF A BOARD, UNDER ITS NEW NAME (a new board renamed on the Contribute
        // tab - BoardKeyMove, 2026-11-01). Every "...ByBoard" setting is keyed by "{hardware}|{board}", found
        // by that name so a new one cannot be forgotten here (UserSettingsTests), with the splitter
        // ratios and the catalogue's keys, which are too; and the board last shown on its hardware.
        // A key already at the new name - a board of that name deleted long ago - gives way.
        // ###########################################################################################
        internal static void MoveBoard(string from, string to)
        {
            if (string.Equals(from, to, StringComparison.Ordinal))
            {
                return;
            }

            foreach (System.Reflection.PropertyInfo property in typeof(UserSettingsData).GetProperties())
            {
                if ((property.Name.EndsWith("ByBoard", StringComparison.Ordinal) || property.Name == nameof(UserSettingsData.SchematicsSplitterRatios)) &&
                    property.GetValue(_data) is System.Collections.IDictionary settings)
                {
                    string? found = settings.Keys.Cast<string>().FirstOrDefault(key => string.Equals(key, from, StringComparison.OrdinalIgnoreCase));

                    if (found is not null)
                    {
                        object? value = settings[found];
                        settings.Remove(found);
                        settings[to] = value;
                    }
                }
            }

            _data.CatalogueUncheckedKeys = UserSettings.WithBoardMoved(_data.CatalogueUncheckedKeys, from, to);
            _data.CatalogueCollapsedKeys = UserSettings.WithBoardMoved(_data.CatalogueCollapsedKeys, from, to);

            string[] fromParts = from.Split('|');
            string[] toParts = to.Split('|');

            if (fromParts.Length == 2 && toParts.Length == 2 &&
                _data.LastBoardByHardware.TryGetValue(fromParts[0], out string? lastBoard) &&
                string.Equals(lastBoard, fromParts[1], StringComparison.OrdinalIgnoreCase))
            {
                _data.LastBoardByHardware.Remove(fromParts[0]);
                _data.LastBoardByHardware[toParts[0]] = toParts[1];
            }

            Logger.Info($"Setting changed: [Board key] [{from}] -> [{to}]");
            Save();
        }

        // The catalogue's keys with the board's - and each of its schematics' - under its new name.
        private static HashSet<string> WithBoardMoved(HashSet<string> keys, string from, string to) =>
            new(
                keys.Select(key =>
                    CatalogueVisibility.KeyComparer.Equals(key, from) ? to
                    : key.StartsWith(from + "|", StringComparison.OrdinalIgnoreCase) ? to + key[from.Length..]
                    : key),
                CatalogueVisibility.KeyComparer);

        // ###########################################################################################
        // Returns the last selected hardware name, or empty when none has been saved.
        // ###########################################################################################
        public static string GetLastHardware()
            => _data.LastHardware ?? string.Empty;

        // ###########################################################################################
        // Persists the last selected hardware name.
        // ###########################################################################################
        public static void SetLastHardware(string hardwareName)
        {
            if (string.IsNullOrWhiteSpace(hardwareName))
                return;

            if (string.Equals(_data.LastHardware, hardwareName, StringComparison.OrdinalIgnoreCase))
                return;

            _data.LastHardware = hardwareName;
            Logger.Info($"Setting changed: [LastHardware] [{hardwareName}]");
            Save();
        }

        // ###########################################################################################
        // Returns the saved last board for a hardware, or null when not found.
        // ###########################################################################################
        public static string? GetLastBoardForHardware(string hardwareName)
        {
            if (string.IsNullOrWhiteSpace(hardwareName))
                return null;

            var match = _data.LastBoardByHardware.FirstOrDefault(kvp =>
                string.Equals(kvp.Key, hardwareName, StringComparison.OrdinalIgnoreCase));

            return string.IsNullOrEmpty(match.Key) ? null : match.Value;
        }

        // ###########################################################################################
        // Persists the last selected board for a specific hardware.
        // ###########################################################################################
        public static void SetLastBoardForHardware(string hardwareName, string boardName)
        {
            if (string.IsNullOrWhiteSpace(hardwareName) || string.IsNullOrWhiteSpace(boardName))
                return;

            var existingKey = _data.LastBoardByHardware.Keys.FirstOrDefault(k =>
                string.Equals(k, hardwareName, StringComparison.OrdinalIgnoreCase));

            if (!string.IsNullOrEmpty(existingKey) &&
                string.Equals(_data.LastBoardByHardware[existingKey], boardName, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            if (!string.IsNullOrEmpty(existingKey) &&
                !string.Equals(existingKey, hardwareName, StringComparison.Ordinal))
            {
                _data.LastBoardByHardware.Remove(existingKey);
            }

            _data.LastBoardByHardware[hardwareName] = boardName;
            Logger.Info($"Setting changed: [LastBoardByHardware] [{hardwareName}] [{boardName}]");
            Save();
        }

        // ###########################################################################################
        // Returns the saved last schematic name for a board key, or null when not found.
        // ###########################################################################################
        public static string? GetLastSchematicForBoard(string boardKey)
        {
            if (string.IsNullOrWhiteSpace(boardKey))
                return null;

            return _data.LastSchematicByBoard.TryGetValue(boardKey, out var schematic)
                ? schematic
                : null;
        }

        // ###########################################################################################
        // Persists the last selected schematic name for a board key.
        // ###########################################################################################
        public static void SetLastSchematicForBoard(string boardKey, string schematicName)
        {
            if (string.IsNullOrWhiteSpace(boardKey) || string.IsNullOrWhiteSpace(schematicName))
                return;

            if (_data.LastSchematicByBoard.TryGetValue(boardKey, out var existingSchematic) &&
                string.Equals(existingSchematic, schematicName, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            _data.LastSchematicByBoard[boardKey] = schematicName;
            Logger.Info($"Setting changed: [LastSchematicByBoard] [{boardKey}] [{schematicName}]");
            Save();
        }

        public static string OscilloscopeHost
        {
            get => string.IsNullOrWhiteSpace(_data.OscilloscopeHost) ? "192.168.0.100" : _data.OscilloscopeHost;
            set
            {
                if (string.Equals(_data.OscilloscopeHost, value, StringComparison.Ordinal))
                    return;

                _data.OscilloscopeHost = value;
                Logger.Info($"Setting changed: [OscilloscopeHost] [{(string.IsNullOrWhiteSpace(value) ? "empty" : value)}]");
                Save();
            }
        }

        public static int OscilloscopePort
        {
            get => _data.OscilloscopePort;
            set
            {
                if (_data.OscilloscopePort == value)
                    return;

                _data.OscilloscopePort = value;
                Logger.Info($"Setting changed: [OscilloscopePort] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Persists whether oscilloscope auto-connect is enabled.
        // ###########################################################################################
        public static bool OscilloscopeAutoConnect
        {
            get => _data.OscilloscopeAutoConnect;
            set
            {
                if (_data.OscilloscopeAutoConnect == value)
                    return;

                _data.OscilloscopeAutoConnect = value;
                Logger.Info($"Setting changed: [OscilloscopeAutoConnect] [{value}]");
                Save();
            }
        }

        // ###########################################################################################
        // Returns the last selected vendor name, or empty when none has been saved.
        // ###########################################################################################
        public static string GetLastOscilloscopeVendor()
            => _data.LastOscilloscopeVendor ?? string.Empty;

        // ###########################################################################################
        // Persists the last selected vendor name.
        // ###########################################################################################
        public static void SetLastOscilloscopeVendor(string vendorName)
        {
            if (string.IsNullOrWhiteSpace(vendorName))
                return;

            if (string.Equals(_data.LastOscilloscopeVendor, vendorName, StringComparison.OrdinalIgnoreCase))
                return;

            _data.LastOscilloscopeVendor = vendorName;
            Logger.Info($"Setting changed: [OscilloscopeVendor] [{vendorName}]");
            Save();
        }

        // ###########################################################################################
        // Returns the saved last series for a vendor, or null when not found.
        // ###########################################################################################
        public static string? GetLastOscilloscopeSeriesForVendor(string vendorName)
        {
            if (string.IsNullOrWhiteSpace(vendorName))
                return null;

            var match = _data.LastOscilloscopeSeriesByVendor.FirstOrDefault(kvp =>
                string.Equals(kvp.Key, vendorName, StringComparison.OrdinalIgnoreCase));

            return string.IsNullOrEmpty(match.Key) ? null : match.Value;
        }

        // ###########################################################################################
        // Persists the last selected series for a specific vendor.
        // ###########################################################################################
        public static void SetLastOscilloscopeSeriesForVendor(string vendorName, string seriesName)
        {
            if (string.IsNullOrWhiteSpace(vendorName) || string.IsNullOrWhiteSpace(seriesName))
                return;

            var existingKey = _data.LastOscilloscopeSeriesByVendor.Keys.FirstOrDefault(k =>
                string.Equals(k, vendorName, StringComparison.OrdinalIgnoreCase));

            if (!string.IsNullOrEmpty(existingKey) &&
                string.Equals(_data.LastOscilloscopeSeriesByVendor[existingKey], seriesName, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            if (!string.IsNullOrEmpty(existingKey) &&
                !string.Equals(existingKey, vendorName, StringComparison.Ordinal))
            {
                _data.LastOscilloscopeSeriesByVendor.Remove(existingKey);
            }

            _data.LastOscilloscopeSeriesByVendor[vendorName] = seriesName;
            Logger.Info($"Setting changed: [OscilloscopeSeriesByVendor] [{vendorName}] [{seriesName}]");
            Save();
        }

        // ###########################################################################################
        // The board's schematic images as CRT last showed them, or null when it never has - see
        // UserSettingsData.SchematicImagesByBoard. A null the settings file holds (a hand edit) is
        // read as nothing: a null entry is skipped, a null name or file is blank.
        // ###########################################################################################
        public static IReadOnlyList<SchematicImage>? GetSchematicImages(string boardKey) =>
            !string.IsNullOrWhiteSpace(boardKey) &&
            _data.SchematicImagesByBoard?.TryGetValue(boardKey, out List<SchematicImageSetting>? images) == true &&
            images is not null
                ? images
                    .Where(image => image is not null)
                    .Select(image => new SchematicImage(image.Name ?? string.Empty, image.File ?? string.Empty))
                    .ToList()
                : null;

        public static void SetSchematicImages(string boardKey, IReadOnlyList<SchematicImage> images)
        {
            if (string.IsNullOrWhiteSpace(boardKey) || images is null)
                return;

            if (GetSchematicImages(boardKey) is { } known && SchematicRenameLog.SameImages(known, images))
                return;

            _data.SchematicImagesByBoard ??= new();
            _data.SchematicImagesByBoard[boardKey] = images
                .Select(image => new SchematicImageSetting { Name = image.Name, File = image.File })
                .ToList();

            Logger.Info($"Setting changed: [SchematicImages] [{boardKey}] [{images.Count} images]");
            Save();
        }

        // ###########################################################################################
        // Retrieves the saved thumbnail sorting layout for a board, if present.
        // ###########################################################################################
        public static List<string>? GetSchematicsOrder(string boardKey)
            => _data.SchematicsOrderByBoard.TryGetValue(boardKey, out var order) ? order : null;

        // ###########################################################################################
        // Persists custom dragged thumbnail layout ordering globally.
        // ###########################################################################################
        public static void SetSchematicsOrder(string boardKey, List<string> order)
        {
            if (string.IsNullOrWhiteSpace(boardKey) || order == null)
                return;

            _data.SchematicsOrderByBoard[boardKey] = order;
            Logger.Info($"Setting changed: [SchematicsOrder] [{boardKey}] [{order.Count} sequenced]");
            Save();
        }

        // ###########################################################################################
        // The folder CRT 3.x and 4.0 saved oscilloscope captures in. NOTHING SAVES THERE SINCE
        // 2026-12-06 - a capture goes into a collection or a baseline - and no control shows or changes
        // it since 2026-12-19 (owner decision, asked: "Remove the whole setting"). It STAYS for the
        // captures already in it: the orphan cleanup deletes nothing inside it, the captures 3.0.0 left
        // in the data folder are moved to it (OscilloscopeCaptureRelocation), it follows CRT 3's "Data"
        // when that is set aside (DataFolders.CaptureFolderAfterSettingAside) - and CRT 3.x and 4.0 read
        // the same settings file.
        //
        // With no folder chosen it is "Oscilloscope images" BESIDE the data folder (code review,
        // 2026-10-13) - beside "Workbooks" and "Drafts". It used to be the data root itself, which the
        // orphan cleanup empties of every file no manifest lists: captures included.
        // ###########################################################################################
        public static string OscilloscopeImageFolder
        {
            get
            {
                if (!string.IsNullOrWhiteSpace(_data.OscilloscopeImageFolder))
                {
                    return _data.OscilloscopeImageFolder;
                }

                return DefaultOscilloscopeImageFolder;
            }
            set
            {
                value ??= string.Empty;

                if (string.Equals(_data.OscilloscopeImageFolder, value, StringComparison.Ordinal))
                {
                    return;
                }

                _data.OscilloscopeImageFolder = value;
                Logger.Info($"Setting changed: [OscilloscopeImageFolder] [{(string.IsNullOrWhiteSpace(value) ? "empty" : value)}]");
                Save();
            }
        }

        // Where captures went when no folder was chosen: "Oscilloscope images" in CRT's own
        // AppData folder, beside "Data", "Workbooks" and "Drafts".
        public static string DefaultOscilloscopeImageFolder =>
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                AppConfig.AppFolderName,
                AppConfig.OscilloscopeImagesFolderName);

    }
}