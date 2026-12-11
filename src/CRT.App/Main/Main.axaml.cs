using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Templates;
using Avalonia.Data;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Theming;
using Handlers.OnlineHandling;
using Handlers.Online;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using Tabs.TabSchematics;
using Handlers.Geometry;

namespace CRT
{
    public partial class Main : Window
    {
        // ###########################################################################################
        // Main is split across partial-class files by area; this file owns construction, window
        // lifecycle (position/size/placement/closing), the tab-visibility switches, and the small
        // shared helpers several other files call into. The others:
        //
        //   Main.Updates.cs           - app update notice, install, data-sync notice and flow
        //   Main.BoardSelection.cs    - hardware/board drop-downs, board loading, catalogue visibility
        //   Main.FirstBoard.cs        - when the first board is drawn, which the splash waits for
        //   Main.SchematicsWindows.cs - detached thumbnails window, fullscreen schematics window
        //   Main.Worklog.cs           - worklog bar, workbook activation, worklog entry mode
        //   Main.Devices.cs           - the worklog bar's two drop-downs: the device, and its workbooks
        //   Main.DeviceList.cs        - the "Workbooks" tab's "My devices" in the left panel while it is shown
        //   BarPickersPanel.cs        - (a class of its own) those drop-downs side by side, each as wide as its text
        //   BarPickerLinePanel.cs     - (a class of its own) a line of those drop-downs, its badge at the end
        //   Main.ComponentPopup.cs    - component filter/search, component info popup, blink, region
        //   Main.Collections.cs       - oscilloscope collections: what a popup collects into, a collection's window
        //                               (Collections/CollectionWindow) and sharing it under the key kept with it
        //   Main.ContributeLists.cs   - the Contribute tab's own lists on the far left, its selector
        //   Main.SideLists.cs         - the category lists on the far left leaving the component list its half
        //   Main.DataSyncStatus.cs    - sync settings reactions, sync status icon, background cleanup
        //   Main.ThemeToggle.cs       - the theme's icon in the top right corner: the moon to go dark, the sun to go light
        //   Main.AppMenu.cs           - "About Classic Repair Toolbox" in macOS's app menu: the "About" tab
        //   Main.Account.cs           - the account window (Account/AccountWindow), opened by the "Maintainer" tab's "Sign in"
        //   Main.ModeHint.cs          - the mode-hint label shown while a mode awaits user action
        //   Main.Notices.cs           - what the notice cards over the tabs' bottom-right corner share
        //   Main.NoticeDemo.cs        - "--demo-notices": every notice played once after launch
        //   Main.NewBoard.cs         - "Add a new board": the create dialog, draft creation, navigation, a new board renamed;
        //                               SelectBoard, which "My drafts" uses too
        //   Main.FirstDraft.cs        - a board's first draft, made when the Contribute tab's first change starts
        //   Main.DraftDrift.cs        - the "official data moved under your draft" banner and report
        //   Main.DraftBadges.cs       - the "Draft" chip on Hardware and Board drop-down entries
        //   Main.SourceSwitchNotice.cs - the banner about the source: "now in BETA - tick BETA to try
        //                                it" or "now in the stable source - switch back from BETA"
        //   Main.DataNeededNotice.cs  - a board checked again on the "Configuration" tab whose data a check left
        //                               out while it was unchecked (DataSyncScope): "Check for new data"
        //   Main.BoardViews.cs        - counting a board as viewed after ten seconds, sending views home
        //   Main.Maintainer.cs        - the Maintainer tab: shown or not, its badge, and the layout while selected
        //   Main.SubmissionChecks.cs  - the Contribute tab's badge, and asking about sent submissions while CRT runs
        //   Main.UpdateRequired.cs    - "CRT has to be updated" over the Contribute and Maintainer tabs when
        //                               the server turns this version away (API revision, or a 426)
        //   Main.SchematicRenames.cs  - a schematic image renamed (published, or in a draft): this
        //                               machine's worklogs and settings that name it follow
        //   Main.SettingsNotice.cs    - "your settings could not be read": started on defaults, and
        //                               where the unreadable file was kept
        //   Main.Problems.cs          - "Something went wrong" (every error nothing else on screen says) and
        //                               "CRT closed unexpectedly" (the last crash, once); "Errors and warnings"
        //   Main.PictureTools.cs      - "Mark components" and "Align KiCad" from the Contribute tab, on
        //                               the Schematics tab and back, "Back to Contribute" after "Show
        //                               on board", and "Edit component" from a component's popup
        //   Main.Tours.cs             - the introduction tours: a tab's tour the first time it is shown, "Tour
        //                               of what's new" after an update, "--show-tours"
        // ###########################################################################################

        // Window placement: tracks the last known normal-state size and position
        private double _restoreWidth;
        private double _restoreHeight;
        private PixelPoint _restorePosition;
        private DispatcherTimer? _windowPlacementSaveTimer;
        private bool _windowPlacementReady = false;

        // Category filter: suppresses saves during programmatic selection changes
        private bool _suppressCategoryFilterSave;

        // ###########################################################################################
        // Suppresses OnHardwareSelectionChanged/OnBoardSelectionChanged while ApplyCatalogueVisibility
        // re-populates the drop-downs' ItemsSource for a hardware/board that is NOT the one currently
        // selected. Reassigning ItemsSource momentarily clears SelectedItem even when the caller then
        // restores the same selected value, which still raises SelectionChanged - and without this
        // flag that cascades into a full board reload (Excel re-read, every schematic bitmap
        // re-decoded, the detached thumbnails window closed and reopened) for a checkbox toggle on
        // hardware/board that has nothing to do with what is on screen. See ApplyCatalogueVisibility.
        // ###########################################################################################
        private bool _suppressBoardHardwareSelectionReload;

        private BoardData? _currentBoardData;

        // The pictures of _currentBoardData, where each lies - worked out by its load, off the UI
        // thread, and handed over as it lands (LoadedBoardPictures). Cleared as a load begins.
        private LoadedBoardPictures? _currentBoardPictures;

        // The board shown's pictures by name - null until its load has worked them out, and never
        // another board's (LoadedBoardPictures.PathsFor).
        internal IReadOnlyDictionary<string, string>? CurrentBoardPicturePaths =>
            this._currentBoardPictures?.PathsFor(this._currentBoardData);

        // Snapshotted alongside _currentBoardData in LoadSelectedBoardAsync, from
        // DataManager.LastLoadedDraftSummary right after that same board's LoadBoardDataAsync call
        // - so every component-list rebuild (there are several call sites: category filter change,
        // search box, "mark all", the component popup) marks drafted rows against the draft that
        // is ACTUALLY behind the board on screen, not whatever DataManager's static happens to hold
        // at the moment of a later rebuild (which could differ if another board load raced in
        // between). BoardDraftSummary.Empty until a board has ever loaded.
        private BoardDraftSummary _currentBoardDraftSummary = BoardDraftSummary.Empty;

        private bool _suppressComponentHighlightUpdate;
        private ComponentInfoWindow? _singleComponentInfoWindow;
        private readonly Dictionary<string, ComponentInfoWindow> _componentInfoWindowsByKey = new(StringComparer.OrdinalIgnoreCase);
        internal bool isHoveringComponent = false;
        private int _boardSelectionLoadVersion;

        // Blink selected highlights
        private DispatcherTimer? _blinkSelectedTimer;
        private bool _blinkSelectedPhaseVisible = true;
        private bool _blinkSelectedEnabled;
        private bool _isShowingDataSyncDisabledBanner;

        // Font Awesome spinner
        private DispatcherTimer? _dataSyncStatusIconSpinTimer;
        private int _dataSyncStatusIconSpinRequestCount;
        private bool _isHoveringDataSyncStatusIcon;

        // ###########################################################################################
        // The workbook id the "Show worklogs" checkbox is currently showing entries for (0 when
        // unchecked). RefreshWorklogBar compares this against the board's current active workbook
        // so switching boards (or the active workbook closing) drops the list view instead of
        // silently carrying it over to whatever workbook happens to be active now.
        // ###########################################################################################
        private int _worklogShowEntriesWorkbookId;

        // ###########################################################################################
        // Suppresses the "Show worklogs" preference save while RefreshWorklogBar seeds the checkbox
        // programmatically. Without it, seeding re-enters OnWorklogShowEntriesCheckedChanged and
        // persists the seeded value as if the user had clicked: selecting a board with no workbook
        // forces the box off, which would overwrite a saved "on" preference for every board and
        // every future session. Same pattern as _suppressCategoryFilterSave above.
        // ###########################################################################################
        private bool _suppressWorklogShowEntriesSave;

        // ###########################################################################################
        // Suppresses OnWorklogJobBoxSelectionChanged while RefreshWorklogBar seeds WorklogJobBox's
        // ItemsSource/SelectedItem programmatically. Without it, seeding the combo box for the newly
        // selected board re-enters ActivateWorkbook for whatever workbook happens to land in
        // SelectedItem - including firing it a second time for the very selection a user just made,
        // and firing it at all on every board switch even though nothing was clicked. Same pattern as
        // _suppressWorklogShowEntriesSave immediately above.
        // ###########################################################################################
        private bool _suppressWorklogJobBoxSave;

        // ###########################################################################################
        // The board OnHardwareSelectionChanged must select, instead of that hardware's saved last
        // board, for the one pass right after the worklog picker switches hardware to reach another
        // board's workbook.
        //
        // Without it that switch costs TWO full board loads: setting HardwareComboBox.SelectedItem
        // runs OnHardwareSelectionChanged synchronously, which picks the saved last board for the new
        // hardware and starts a complete OnBoardSelectionChanged for it (Excel, thumbnails, KiCad) -
        // and only then does the picker set the board it actually wanted, starting a second load. The
        // user sees the wrong board flash past, and the intermediate selection writes itself to
        // UserSettings.SetLastBoardForHardware as if they had chosen it.
        //
        // Cleared by OnHardwareSelectionChanged as soon as it has been honoured, so it can never
        // affect a later, unrelated hardware change.
        // ###########################################################################################
        private string? _pendingBoardSelectionOverride;

        // Region toggle: local override, does not affect the global setting
        private string _localRegion = UserSettings.Region;

        public string LocalRegion => this._localRegion;
        public BoardData? CurrentBoardData => this._currentBoardData;
        private bool _suppressRegionToggle;

        // Cascading offset for multiple popups
        private int _popupCascadeOffset = 0;

        // Fullscreen
        private SchematicsFullscreenWindow? _schematicsFullscreenWindow;

        // Detached schematics thumbnails window
        private SchematicsThumbnailsWindow? _schematicsThumbnailsWindow;

        // Set while CloseThumbnailsWindowForReopen is closing the current detached window in order to
        // reopen a fresh one (a board change, or the per-board setting being toggled). Tells the
        // window's own Closed handler this is bookkeeping, not the user dismissing the window - so it
        // must not turn detached mode OFF (via SetThumbnailsDetached) for the board that window
        // belonged to, which is still meant to stay detached the next time it is shown.
        //
        // Held as the WINDOW INSTANCE being closed rather than as a bool, and captured into that
        // window's Closed closure, so the signal cannot depend on Closed firing before the clearing
        // code runs. A bool cleared in a finally block assumed Close() raises Closed synchronously;
        // if a platform ever deferred it, the handler would read a cleared flag and silently turn the
        // user's detach setting off on an ordinary board change.
        private SchematicsThumbnailsWindow? _thumbnailsWindowClosingForReopen;

        // True while the schematics fullscreen window is being closed. While fullscreen is open it
        // OWNS the detached thumbnails window (see ReownSchematicsThumbnailsWindow), and closing an
        // owner closes what it owns - so the thumbnails window's Closed handler must not read that
        // cascade as the user dismissing it and turn the detach setting off. See
        // ReopenThumbnailsWindowAfterFullscreenClosed, which brings it back re-owned by this window.
        private bool _isClosingFullscreenWindow;

        // True from the moment this window starts closing. Lets owned windows tell "the user closed
        // me" apart from "the application is exiting" - see OnWindowClosing.
        private bool _isApplicationShuttingDown;

        // Set once the contributor has answered the Drafts tab's "unsaved table edits" prompt on
        // the way out (saved them, or chose to discard them), so the Close() that follows is not
        // stopped by the same prompt again. See OnWindowClosing.
        private bool _unsavedTableEditsSettledForExit;

        // Set once a round of deep captures has put the oscilloscope back on the way out (PutOscilloscopeBackAsync), so the Close() that
        // follows goes ahead.
        private bool _oscilloscopePutBackForExit;

        // Lets a headless test put the window into the shutting-down state without actually closing
        // it, which would tear the test's own window down. Set by OnWindowClosing in the real app.
        internal bool IsApplicationShuttingDownForTests
        {
            get => this._isApplicationShuttingDown;
            set => this._isApplicationShuttingDown = value;
        }

        // Whether the detached thumbnails window is currently open, for tests that need to assert
        // the open/close half of ApplyThumbnailsDetachedState without reaching into the field.
        internal bool IsThumbnailsWindowOpenForTests => this._schematicsThumbnailsWindow != null;

        // Closes the detached thumbnails window the way the user's own OS close button does, so a
        // test can drive the Closed handler's "did the user dismiss it" branch.
        internal void CloseThumbnailsWindowAsUserForTests() => this._schematicsThumbnailsWindow?.Close();

        // Stands in for the hardware/board dropdown selection, so a headless test can drive the
        // PER-BOARD half of the detached-thumbnails feature. The same override-then-real pattern
        // TabWorkbooks.BoardKeyOverrideForTests uses, and for the same reason: selecting a board for
        // real means populating the dropdowns, which raises OnBoardSelectionChanged and loads the
        // board's Excel data off disk. null (the default) leaves GetCurrentBoardKey reading the real
        // dropdowns exactly as the shipped app does.
        internal string? BoardKeyOverrideForTests { get; set; }

        // Exposes the Oscilloscope tab control so other UI windows can route scope actions through it.
        public TabOscilloscope TabOscilloscopeControl => this.TabOscilloscope;

        private readonly TaskCompletionSource<bool> thisWindowOpenedCompletionSource =
    new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> thisBackgroundStartupSyncCompletionSource =
            new(TaskCreationOptions.RunContinuationsAsynchronously);

        private bool thisHasScheduledOrphanAndUnusedFileCleanup;
        public Main()
        {
            InitializeComponent();

            this.TabSchematicsControl.Initialize(this);
            this.TabSchematicsControl.PictureSettled += this.OnPictureSettled;
            this.WirePictureTools();
            this.TabOverview.Initialize(this);
            this.TabWorkbooks.Initialize(this);

            // The "Resources" tab is filled as it is shown (Main.BoardSelection.cs, ShowResources).
            this.TabResources.AttachedToVisualTree += (_, _) => this.ShowResourcesWanted();

            // The tab's "My devices" stands in the left panel while it is shown (Main.DeviceList.cs).
            this.PlaceDeviceList();

            // The category lists never take the component list's room (Main.SideLists.cs).
            this.WireSideLists();
            this.TabDrafts.Initialize(this);
            this.TabConfiguration.Initialize(this);
            this.WireThemeToggle();
            this.TabMaintainer.UseRememberedChoices(
                UserSettings.MaintainerTableFilter,
                filter => UserSettings.MaintainerTableFilter = filter);
            this.TabMaintainer.UseRememberedComparison(
                UserSettings.MaintainerCompareSources,
                compare => UserSettings.MaintainerCompareSources = compare);
            this.TabMaintainer.UseRememberedSelections(
                UserSettings.MaintainerLastSubmissionId,
                UserSettings.MaintainerLastBetaBoardId,
                id => UserSettings.MaintainerLastSubmissionId = id,
                boardId => UserSettings.MaintainerLastBetaBoardId = boardId,
                UserSettings.MaintainerLastBoardId,
                boardId => UserSettings.MaintainerLastBoardId = boardId);
            this.TabMaintainer.UseTabBadge(() => this.MaintainerTabBadgeCanBeSeen, this.ShowMaintainerTabBadge);
            this.TabMaintainer.SignedInChanged += this.ShareMaintainerSignIn;
            this.WireAccountWindow();

            // The "Oscilloscope" tab's "Collections" list (Main.Collections.cs).
            this.HandCollectionsToOscilloscopeTab();

            // "CRT has to be updated" on either tab: its one button (Main.UpdateRequired.cs).
            this.TabDrafts.UpdateRequiredActionClicked += this.OnUpdateRequiredAction;
            this.TabMaintainer.UpdateRequiredActionClicked += this.OnUpdateRequiredAction;

            this.MainTabControl.SelectionChanged += this.OnMainTabControlSelectionChanged;

            // A SHIFT held as CRT's window goes behind another is let go of: let go of there, the "Schematics" tab never heard
            // it, and its pins stayed numbered (code review, 2026-11-18).
            this.Deactivated += (_, _) => this.LetGoOfShiftForSchematics();

            this.ApplyOscilloscopeTabVisibility();

            // Refreshes the worklog surfaces itself on the enable side, so no separate
            // RefreshWorklogBar() call belongs here. There used to be one, and by the time
            // TabWorkbooks.Initialize above had handed the tab its MainWindow it was no longer
            // cheap - it reached ReadAllWorkbooks (a directory scan plus a JSON parse per workbook)
            // and GetEntries synchronously, inside the constructor, before first paint.
            //
            // Nothing is lost by not refreshing here: the hardware/board combos are not populated
            // until PopulateHardwareDropDown, which now runs in StartAsync rather than later in this
            // constructor, so GetCurrentBoardKey returns empty at this point and there is no board
            // whose workbooks could be shown. That population raises OnBoardSelectionChanged, which
            // refreshes with a real board key.
            this.ApplyWorklogBarVisibility();

            // Hidden unless "Enable Maintainer tab" is ticked (Main.Maintainer.cs). Before the
            // sidebar's width is restored below, which is fine: the Maintainer tab cannot be the
            // selected one yet, so no layout is collapsed.
            this.ApplyMaintainerTabVisibility();

            // Only collapses the inline thumbnail column here if the setting is already on -
            // opening the detached window itself is deferred to OnWindowFirstOpened, since
            // Window.Show requires its owner to already be visible, which this window is not yet
            // at constructor time.
            if (UserSettings.DetachSchematicsThumbnails)
            {
                this.TabSchematicsControl.EnterThumbnailsDetachedMode();
            }

            // Restore left panel width from settings
            this.RootGrid.ColumnDefinitions[0].Width = new GridLength(UserSettings.LeftPanelWidth);
            this.RootGrid.ColumnDefinitions[2].Width = new GridLength(1, GridUnitType.Star);

            // The mode hint clears on the first press anywhere. Tunnel, so it runs before the press
            // reaches the control that was clicked and cannot be swallowed by one that marks the
            // event handled - the schematic image does exactly that when an area drag begins,
            // which is the most likely first click after the hint appears.
            this.AddHandler(
                InputElement.PointerPressedEvent,
                this.OnModeHintDismissPointerPressed,
                RoutingStrategies.Tunnel);

            // The notices: sized to the tabs, and a card that has just appeared lets clicks through
            // for a moment (Main.Notices.cs).
            this.WireNotices();

            // The data-check card keeps its widest while files come in (Main.DataSyncStatus.cs).
            this.WireDataCheckWidthHold();

            // Subscribe to splitter pointer-release to persist positions when a drag ends.
            // handledEventsToo: true is required because GridSplitter marks the event as handled.
            this.MainSplitter.AddHandler(
                InputElement.PointerReleasedEvent,
                this.OnMainSplitterPointerReleased,
                RoutingStrategies.Bubble,
                handledEventsToo: true);

            // Initialize restore values from settings, then apply window placement before Show()
            // so Normal windows appear at the right place/size with zero flicker.
            // Maximized windows are positioned on the saved screen before being maximized so the
            // OS maximizes them on the correct monitor.
            this._restoreWidth = Math.Max(this.MinWidth, UserSettings.WindowWidth);
            this._restoreHeight = Math.Max(this.MinHeight, UserSettings.WindowHeight);
            this._restorePosition = new PixelPoint(UserSettings.WindowX, UserSettings.WindowY);

            // Wireup "blink" button
            this.BlinkSelectedCheckBox.IsChecked = UserSettings.BlinkSelected;

            if (UserSettings.HasWindowPlacement)
            {
                this.WindowStartupLocation = WindowStartupLocation.Manual;
                this.Width = this._restoreWidth;
                this.Height = this._restoreHeight;

                if (UserSettings.WindowState == nameof(Avalonia.Controls.WindowState.Maximized))
                {
                    // Place anywhere on the saved screen so the OS maximizes it there
                    this.Position = new PixelPoint(UserSettings.WindowScreenX + 100, UserSettings.WindowScreenY + 100);
                    this.WindowState = Avalonia.Controls.WindowState.Maximized;
                }
                else
                {
                    this.Position = this._restorePosition;
                }
            }

            this.Opened += this.OnWindowFirstOpened;
            this.Closing += this.OnWindowClosing;
            this.Closed += this.OnWindowClosed;

            this.UpdateRegionButtonsState();
            this.HardwareComboBox.SelectionChanged += this.OnHardwareSelectionChanged;
            this.BoardComboBox.SelectionChanged += this.OnBoardSelectionChanged;
            this.CategoryFilterListBox.SelectionChanged += this.OnCategoryFilterSelectionChanged;
            this.ComponentFilterListBox.SelectionChanged += this.OnComponentFilterSelectionChanged;
            this.WireContributeLists();

            // The worklog bar's two drop-downs - the device and its workbooks, each line ending in its status
            // (Main.Devices.cs).
            this.WireDevicePicker();

            // The introduction tours: what is remembered as one ends, and the "Configuration" tab's "Take the
            // introduction tours again" (Main.Tours.cs).
            this.WireTours();

            var versionString = AppConfig.AppDisplayVersionString;
            var assembly = Assembly.GetExecutingAssembly();

            this.PopulateAboutTab(assembly, versionString);

            this.Title = versionString != "0.0.0"
                ? $"Classic Repair Toolbox {versionString}"
                : "Classic Repair Toolbox";

            this.AddHandler(
                InputElement.PointerPressedEvent,
                this.OnMainPointerPressedCloseSinglePopup,
                RoutingStrategies.Bubble,
                handledEventsToo: true
            );

            this.AddHandler(
                InputElement.KeyDownEvent,
                this.OnMainKeyDownCloseSinglePopup,
                RoutingStrategies.Tunnel,
                handledEventsToo: true
            );

            this.AddHandler(
                InputElement.KeyUpEvent,
                this.OnMainKeyUpForSchematics,
                RoutingStrategies.Tunnel,
                handledEventsToo: true
            );

            this.AddHandler(
                InputElement.PointerReleasedEvent,
                (s, e) =>
            {
                Dispatcher.UIThread.Post(() =>
                {
                    // Abort stealing focus if another window (like the component popup) is currently active
                    if (!this.IsActive)
                    {
                        return;
                    }

                    if (this.ShouldReturnFocusToComponentSearch())
                    {
                        this.ComponentSearchTextBox.Focus();
                    }
                }, DispatcherPriority.Background);
            },
            RoutingStrategies.Bubble,
            handledEventsToo: true
        );

            UserSettings.CheckDataOnLaunchChanged += this.OnCheckDataOnLaunchSettingChanged;
            UserSettings.WorkbooksScopeChanged += this.OnWorkbooksScopeSettingChanged;
            UserSettings.DeviceSortingChanged += this.OnWorkbooksScopeSettingChanged;
            UserSettings.WorklogCurrencyChanged += this.OnWorklogCurrencySettingChanged;
            this.UpdateDataSyncStatusIcon();
        }

        // ###########################################################################################
        // Everything the window does that reaches OUTSIDE itself: the hardware/board data it reads
        // from DataManager, the update check (real HTTP) and the background data sync (network).
        //
        // These deliberately do NOT run from the constructor. Constructing Main used to mean hitting
        // the network and DataManager's static state, so no test could build the window at all - the
        // largest file in the app sat at zero coverage purely because of where these three calls
        // lived. Splitting construction from startup is the same shape as HeadlessTestApp, which
        // inherits the real App and skips its OnFrameworkInitializationCompleted for the same reason.
        //
        // App.OnFrameworkInitializationCompleted calls this BEFORE Show(), which is what keeps the
        // running app behaving as before: the constructor used to populate the combos, so the window
        // was fully populated by the time it was first painted. Calling this after Show() instead
        // would paint an empty hardware/board dropdown and an empty component list for the duration
        // of the first board load, and would let OnWindowFirstOpened run before that load rather
        // than after it. Tests construct Main and never call this.
        //
        // Fire-and-forget by design (the caller does not await it): StartBackgroundSyncAsync was
        // already an async void started from the constructor, so awaiting it here would hold up the
        // splash close and change startup timing, which App logs as a StartupTimeline milestone.
        //
        // Which is also why this catches: the caller discards the returned Task, so without a catch
        // an exception thrown before the first await - PopulateHardwareDropDown cascades
        // synchronously into the whole first board load - would fault a Task nobody observes.
        // TaskScheduler.UnobservedTaskException only fires when that Task is finalised, so the
        // report would be arbitrarily late or never arrive at all; the old async void path reached
        // the logger immediately. Logging here restores that.
        // ###########################################################################################
        internal async Task StartAsync()
        {
            try
            {
                // Board views count from here on, before the first board load below - and never in a
                // test, which does not run this (Main.BoardViews.cs).
                this.StartCountingBoardViews();

                // A settings file that could not be read was kept, and CRT started on defaults - said
                // before anything else (Main.SettingsNotice.cs).
                this.ShowSettingsUnreadableNoticeIfNeeded();
                this.ShowReceiptsUnreadableNoticeIfNeeded();

                // A 4.1.0 pre-release's collections into its own folder, before any popup reads them - here, never in a test,
                // which does not run this and would move the user's folder (Main.Collections.cs).
                Main.TakeOverEarlierCollections();

                // What went wrong from here on - and before, at launch - and a crash last time (Main.Problems.cs).
                // STARTED here and AWAITED only once the first board load has begun (2026-11-09): it reads the
                // crash file off the UI thread, and awaited first it handed the window back to App before the
                // drop-downs were filled - shown, it stood empty until that read came back and the load began.
                Task sayingProblems = this.StartSayingProblemsAsync();

                if (DataManager.DataUpdateRequiresAppUpdate)
                {
                    this.ShowMainExcelRequiresAppUpdateBanner();
                }

                // Populates the hardware combo box, whose SelectionChanged cascades synchronously into
                // OnBoardSelectionChanged and so triggers the first board load. This ran in the
                // constructor before the WorklogJobBox.ItemTemplate above was assigned; running it here
                // means that template is always in place before RefreshWorklogBar can populate the box.
                this.PopulateHardwareDropDown();

                // Drafts (session 2b) are listed across every board, not just the one just
                // selected, so this only needs DataManager.HardwareBoards to exist - which
                // PopulateHardwareDropDown just guaranteed - rather than a board-specific load.
                // Calling it in the constructor would always find an empty HardwareBoards list
                // (see this method's own header comment on why that population moved here).
                this.ApplyContributeTabState();

                // The introduction tours may start from here on - the first a moment after the window opens, never in
                // a test, which does not run this (Main.Tours.cs).
                this.StartOfferingTours();

                await sayingProblems;

                if (UserSettings.CheckVersionOnLaunch)
                {
                    _ = this.CheckForAppUpdateNowAsync();
                }

                // Does the server still serve this CRT? Asked before the sync, which is awaited, so
                // the Drafts and Maintainer tabs say "CRT has to be updated" as early as possible
                // (owner request, 2026-10-09; Main.UpdateRequired.cs) - and only when either tab is
                // in use, now or later (code review, same day). Not awaited.
                this.StartAppUpdateRequiredChecks();

                // The scope models listed again by a data check: the Oscilloscope tab follows at once.
                this.StartFollowingScopeModels();

                await this.StartBackgroundSyncAsync();

                // "--demo-notices": every notice once, after the launch check has said its piece
                // (Main.NoticeDemo.cs). Not awaited; it catches its own failures.
                if (SimulationOptions.Current.DemoNotices)
                {
                    _ = this.PlayNoticeDemoAsync();
                }

                // ###########################################################################################
                // ASK THE SERVER WHETHER A MAINTAINER HAS REPLIED (owner report, 2026-09-22).
                //
                // *** THIS ONLY EVER RAN FROM A BUTTON BEFORE. *** Receipts were loaded from disk at
                // startup, but nothing asked the server until the contributor opened "My submissions"
                // and pressed Refresh - so a request for changes sat unseen behind a button they had
                // no reason to press. Launching the app is exactly when somebody expects to be told.
                //
                // NOT AWAITED, on purpose. It is a network call whose answer changes nothing the
                // user is currently looking at, and startup timing is a logged milestone
                // (StartupTimeline) that a server round trip must not enter into. It costs nothing
                // at all for a user who has never submitted: RefreshQuietlyAsync returns without a
                // request when there is nothing still open to ask about.
                //
                // Every failure inside is swallowed and logged there - see its header for why an
                // unobserved faulted Task would be the worst possible shape for this.
                //
                // ###########################################################################################
                // RETIRE ANY DRAFT THE PUBLISHED DATA HAS NOW ABSORBED (owner request,
                // 2026-09-23).
                //
                // *** HERE, RATHER THAN AT THE MOMENT OF PUBLISHING, BECAUSE THE TEST NEEDS THE SYNCED
                // BOARD. *** The rule is not "the server says published", it is "the draft says
                // nothing the published board does not" - see DraftRetirement. That comparison can
                // only be made once the sync above has brought the new board down, which is why this
                // sits after the awaited StartBackgroundSyncAsync.
                //
                // *** onFinished, NOT onChanged (code review, 2026-09-25). *** It used to run only when
                // a receipt MOVED during this launch, and a receipt that had already reached its last
                // state by an earlier launch never moves again - so a draft whose synced board
                // arrived one launch late was never retired. Retirement depends on a state, so it
                // runs after every check, whatever it found - it costs nothing when no receipt is
                // published.
                // ###########################################################################################
                _ = SubmissionStatusRefresh.RefreshQuietlyAsync(
                    new SubmissionClient().GetStatusAsync,
                    DateTimeOffset.UtcNow,
                    onFinished: changedCount => Dispatcher.UIThread.Post(() => _ = this.RetirePublishedDraftsAsync()),
                    onOutdated: message => Dispatcher.UIThread.Post(() => this.ShowSubmissionChecksOutdated(message)));

                // A discarded draft the server was not told about yet - discarded with no network -
                // is reported now (owner request, 2026-09-28; see DraftDiscardReporter).
                _ = DraftDiscardReporter.ReportPendingAsync(new SubmissionClient().ReportDraftDiscardedAsync);

                // The Maintainer tab's badge: the remembered sign-in, restored quietly now rather
                // than when the tab is first opened (owner request, 2026-09-30; Main.Maintainer.cs).
                this.StartMaintainerBadge();

                // The Drafts tab's badge: the launch check above, again every minute while CRT runs
                // (owner request, 2026-09-30; Main.SubmissionChecks.cs).
                this.StartSubmissionChecks();
            }
            catch (Exception ex)
            {
                Logger.Critical($"Main.StartAsync failed: {ex}");

                // No first board is coming from a start that failed: the splash waits no longer (Main.FirstBoard.cs).
                this.FirstBoardDone();
            }
        }

        // ###########################################################################################
        // Saves the left panel width after the main splitter drag ends.
        // ###########################################################################################
        private void OnMainSplitterPointerReleased(object? sender, PointerReleasedEventArgs e)
        {
            // Never while the Maintainer tab has collapsed the sidebar: its width is 0 then, and the
            // next launch would open with no sidebar at all (Main.Maintainer.cs).
            Dispatcher.UIThread.Post(() =>
            {
                if (!this.IsMaintainerLayoutActive)
                    UserSettings.LeftPanelWidth = this.LeftPanel.Bounds.Width;
            });
        }

        // ###########################################################################################
        // On first open: validates the saved position is on a live screen and focuses the search.
        // ###########################################################################################
        private void OnWindowFirstOpened(object? sender, EventArgs e)
        {
            this.Opened -= this.OnWindowFirstOpened;

            // Views a send could not deliver are tried again while the window is open.
            this.StartBoardViewRetries();

            // Deferred from the constructor - see its own comment. The constructor already collapsed
            // the inline column if the GLOBAL setting was on; ApplyThumbnailsDetachedState below
            // re-derives the real answer (global, or per-board once RememberThumbnailWindowSettingsPerBoard
            // is on and PopulateHardwareDropDown has since selected a real board - see
            // ApplyThumbnailsDetachedStateForBoardChange's own skip-before-first-open guard, which is
            // what left this as the one place the STARTUP board's state gets applied) and both opens
            // the window and brings the column in or out of line with it, so it is safe to call
            // unconditionally rather than only for the "on" case.
            //
            // No fullscreen guard: the two modes COMPOSE (see ApplyThumbnailsDetachedState). The
            // gallery binds to the tab's own hosted ListBox, which travels WITH the tab into the
            // fullscreen window and keeps working from there, so a detached window opened during
            // fullscreen is fully usable rather than wired to something unreachable.
            this.ApplyThumbnailsDetachedState();

            if (UserSettings.HasWindowPlacement && this.WindowState == Avalonia.Controls.WindowState.Normal)
            {
                if (UserSettings.WindowState == nameof(Avalonia.Controls.WindowState.Maximized))
                {
                    // Some Linux window managers (X11/Wayland) ignore a Maximized WindowState set
                    // before the window is shown/mapped, since the WM only honors the maximize
                    // request once it can see the window. Re-assert it now that the window is open.
                    this.WindowState = Avalonia.Controls.WindowState.Maximized;
                }
                else
                {
                    double scaling = this.RenderScaling > 0 ? this.RenderScaling : 1.0;
                    int centerX = this._restorePosition.X + (int)((this._restoreWidth * scaling) / 2);
                    int centerY = this._restorePosition.Y + (int)((this._restoreHeight * scaling) / 2);

                    bool isOnScreen = this.Screens.All.Any(s =>
                        centerX >= s.Bounds.X &&
                        centerY >= s.Bounds.Y &&
                        centerX < s.Bounds.X + s.Bounds.Width &&
                        centerY < s.Bounds.Y + s.Bounds.Height);

                    if (!isOnScreen)
                    {
                        var primary = this.Screens.Primary;
                        if (primary != null)
                        {
                            this.Position = new PixelPoint(
                                primary.Bounds.X + Math.Max(0, (primary.Bounds.Width - (int)(this.Width * scaling)) / 2),
                                primary.Bounds.Y + Math.Max(0, (primary.Bounds.Height - (int)(this.Height * scaling)) / 2));
                        }
                    }
                }
            }

            this.PropertyChanged += (s, args) =>
            {
                if (!this._windowPlacementReady)
                    return;

                if (args.Property == Window.WindowStateProperty)
                    this.ScheduleWindowPlacementSave();
            };

            this.PositionChanged += this.OnWindowPositionChanged;
            this.SizeChanged += this.OnWindowSizeChanged;

            this.thisWindowOpenedCompletionSource.TrySetResult(true);
            this.ScheduleOrphanAndUnusedFileCleanupIfEnabled();
            this.SweepKiCadCopiesSoon();

            Dispatcher.UIThread.Post(() => this._windowPlacementReady = true, DispatcherPriority.Background);

            Dispatcher.UIThread.Post(() =>
            {
                this.TabOscilloscopeControl.InitializeForMainWindow(this);
            }, DispatcherPriority.Background);

            Dispatcher.UIThread.Post(() =>
            {
                this.ComponentSearchTextBox?.Focus();
            }, DispatcherPriority.Background);
        }

        // ###########################################################################################
        // Shows or hides the "Oscilloscope" tab to match the "Enable network connected oscilloscope
        // tab" configuration setting. If the tab is hidden while it is the selected one, selection
        // falls back to the first still-visible tab so the tab control never shows an empty page.
        //
        // The same setting also governs auto-connect and the oscilloscope rows in the component info
        // popups, so the tab is told to stop or resume its background work and any popup that is
        // already open is refreshed here, rather than only when it is next opened.
        // ###########################################################################################
        public void ApplyOscilloscopeTabVisibility()
        {
            if (this.OscilloscopeTabItem == null || this.MainTabControl == null)
                return;

            bool isEnabled = UserSettings.EnableNetworkConnectedOscilloscopeTab;
            this.OscilloscopeTabItem.IsVisible = isEnabled;

            this.TabOscilloscopeControl.ApplyOscilloscopeTabAvailability();

            this.UpdateComponentInfoWindowsOscilloscopeSessionState(
                this.TabOscilloscopeControl.HasSeenEstablishedOscilloscopeSessionForTitleState(),
                this.TabOscilloscopeControl.HasActiveEstablishedOscilloscopeSessionForTitleState());

            if (isEnabled)
                return;

            this.MoveSelectionOffHiddenTab(this.OscilloscopeTabItem);
        }

        // ###########################################################################################
        // Moves tab selection to the first still-visible tab, but only if the tab just hidden is the
        // one currently selected - otherwise the tab control is left showing an empty page.
        //
        // One helper rather than a copy in each Apply*Visibility: there are two conditional tabs now
        // (Oscilloscope and Workbooks) and the block was verbatim in both. Each caller keeps only its
        // own feature-specific teardown.
        // ###########################################################################################
        private void MoveSelectionOffHiddenTab(TabItem? hiddenTab)
        {
            if (this.MainTabControl == null || !ReferenceEquals(this.MainTabControl.SelectedItem, hiddenTab))
                return;

            var firstVisibleTab = this.MainTabControl.Items
                .OfType<TabItem>()
                .FirstOrDefault(tab => tab.IsVisible);

            if (firstVisibleTab != null)
                this.MainTabControl.SelectedItem = firstVisibleTab;
        }

        // ###########################################################################################
        // Shows or hides the permanent worklog bar above the tabs AND the "Workbooks" tab to match
        // the "Enable Worklog" configuration setting - and, when switching the feature off, tears
        // down everything the feature had put on the schematic.
        //
        // Hiding the bar alone was not enough: the entry overlays, "#N" badges and thumbnail pills
        // all stayed drawn and clickable, and any active entry-drawing mode stayed live with its
        // cross cursor - while the only controls that could dismiss them had just been hidden.
        //
        // The Workbooks tab is part of the same feature and follows the same switch, so it is
        // driven from here rather than from a second method that could fall out of step. As with
        // the oscilloscope tab, hiding it while it is the SELECTED tab moves selection to the first
        // still-visible tab, otherwise the tab control would be left showing an empty page.
        // ###########################################################################################
        public void ApplyWorklogBarVisibility()
        {
            if (this.WorklogBar == null)
                return;

            bool isEnabled = UserSettings.EnableWorklog;
            // Never shown over the Maintainer tab, which hides it while selected (Main.Maintainer.cs).
            this.WorklogBar.IsVisible = isEnabled && !this.IsMaintainerLayoutActive;

            if (this.WorkbooksTabItem != null)
                this.WorkbooksTabItem.IsVisible = isEnabled;

            if (isEnabled)
            {
                // Rebuilt BEFORE the early return, matching ApplyOscilloscopeTabVisibility's own
                // enable-side work: the tab was hidden while board changes and worklog edits went on
                // behind it (RefreshWorklogBar rebuilds it, but this method is what makes it visible
                // again), so re-ticking "Enable Worklog" would otherwise reveal whatever was last
                // rendered - which board, and which workbook, is anyone's guess.
                this.RefreshWorklogBar();
                return;
            }

            this.TabSchematicsControl.CancelWorklogEntryMode();
            this.TabSchematicsControl.SetShowWorklogEntriesList(false, 0);
            this._worklogShowEntriesWorkbookId = 0;

            // The device picker is in the bar, and goes with it.
            this.MoveSelectionOffHiddenTab(this.WorkbooksTabItem);
        }

        // ###########################################################################################
        // Re-runs the current board's load so "View boards as officially published" (session 2b)
        // takes effect immediately rather than on the next board switch. Delegates to the same
        // reload ApplyCatalogueVisibility uses - see that method's private counterpart for why one
        // shared reload exists rather than a second near-identical one.
        // ###########################################################################################
        public void ApplyViewOfficialPublishedOnly()
        {
            this.ReloadCurrentBoardForCatalogueVisibility();
        }

        // ###########################################################################################
        // The Contribute tab's state, read again whenever the set of drafts could have changed: at
        // startup, after a board load, after a discard, a save or a retirement. The tab is ALWAYS on
        // screen since CRT 4.0 step 2 (one tab for Contribute and Drafts); what follows the drafts is
        // its rows ("My drafts"), the drop-downs' "Draft" chips, the title's colour - IndianRed while a
        // draft exists - and its badge, the unread maintainer feedback.
        //
        // *** "IN USE" IS WHAT THE DRAFTS TAB'S VISIBILITY WAS. *** A draft, or unread feedback on
        // something sent: only then does CRT ask the server whether it still serves this version
        // (AskApiRevisionOnceInUse) - somebody who has never contributed is never asked.
        // ###########################################################################################
        public void ApplyContributeTabState()
        {
            if (this.ContributeTabItem == null)
                return;

            this.TabDrafts.RefreshDrafts();

            // The Hardware/Board drop-downs' "Draft" chips follow the list just rebuilt - see
            // Main.DraftBadges.cs.
            this.ApplyDraftBadges();

            int unread = SubmissionReceiptStore.UnreadCommentCount();
            bool hasAnyDrafts = this.TabDrafts.Drafts.Count > 0;

            // The tab's own badge: the same count as "My submissions" inside it (Main.SubmissionChecks.cs).
            this.ShowContributeTabBadge(unread);

            this.ContributeTabHeaderText.Classes.Set("hasDrafts", hasAnyDrafts);

            this.thisContributionInUse = hasAnyDrafts || unread > 0;

            // In use for the first time: does the server still serve this CRT? (Main.UpdateRequired.cs)
            this.AskApiRevisionOnceInUse();
        }

        // A draft exists, or unread feedback on something sent - see ApplyContributeTabState.
        private bool thisContributionInUse;

        internal bool ContributionInUseForTests => this.thisContributionInUse;

        // ###########################################################################################
        // The board shown, handed to the Contribute tab - its draft as it reads now, the region shown,
        // and the components its draft changed (the same mark the component list shows).
        // ###########################################################################################
        internal void ShowBoardInContributeTab(HardwareBoardEntry? entry)
        {
            // What narrows its list is what was left on this board - never another board's.
            this.UseContributeListsOfBoardShown();

            this.TabDrafts.ShowBoard(
                entry,
                this._currentBoardData,
                this._localRegion,
                this._currentBoardDraftSummary.DraftedComponentBoardLabels);

            // "Back to Contribute" was about the board shown before (Main.PictureTools.cs).
            this.FollowBackToContributeAfterLoad();
        }

        // ###########################################################################################
        // Deletes any local draft whose work is now in the published data (owner request,
        // 2026-09-23).
        //
        // *** THE DECISION IS DraftRetirement'S, NOT THIS METHOD'S. *** Everything about when a
        // draft may safely go - published state, equality with the synced board, never a
        // draft-only board - lives in that pure class so it is unit tested rather than trusted.
        // What happens here is only the deletion and the logging, which is the same division
        // TabDrafts' own Discard button keeps.
        //
        // *** THIS DELETES A FOLDER WITHOUT ASKING, so it is worth saying plainly why that is
        // acceptable here and nowhere else in the drafts flow. *** The manual Discard button
        // confirms first because it destroys work that exists in only one place. This path runs
        // only when the draft has been proved to contain NOTHING the published board does not
        // already carry - so the bytes it removes are a duplicate of data the sync will hand back
        // on demand. There is nothing to lose and therefore nothing to confirm; the project owner
        // asked for it to be automatic precisely so a contributor does not have to remember.
        //
        // Failures are logged and swallowed. This runs unattended on the launch path, and a
        // locked folder must cost a stale row rather than an error dialog on somebody's way in.
        //
        // *** THE SEQUENCING IS PublishedDraftRetirer'S (code review, 2026-09-25). *** The check
        // runs OFF the UI thread (it parses two workbooks and reads every file per draft - it used
        // to freeze the window inside a Post), each draft is re-stamped just before it is deleted,
        // a draft whose table holds unsaved edits is kept, and the board cache is cleared for every
        // folder touched. If the board ON SCREEN was one of them it is reloaded, the same way the
        // manual Discard button refreshes - it used to keep showing rows and "drafted" tints read
        // from a folder that no longer existed.
        //
        // Called after the launch status check and after "My submissions" closes (its Refresh can
        // mark a submission published), and always ends by refreshing the Drafts tab and chips.
        //
        // *** EXCEPT FROM THE MINUTE CHECK, WHEN NOTHING CHANGED (code review, 2026-10-04). ***
        // `refreshDraftsTab` false skips that refresh unless a draft was retired: rebuilding every
        // draft row (a directory listing per sent draft) and both drop-down templates once a minute,
        // for a receipt that has said "changes requested" for weeks, bought nothing. The minute
        // check passes whether a receipt moved; retirement itself still runs every time - it
        // depends on a state, not a change (Main.SubmissionChecks.cs).
        //
        // A pre-release retires against the test server's stable data too (owner decision, 2026-11-14; the header of
        // ContributionServer says why it once did not).
        // ###########################################################################################
        internal async Task RetirePublishedDraftsAsync(bool refreshDraftsTab = true)
        {
            // The receipts have just been brought up to date (this runs after every status check),
            // so this is where a submission reaching production is first seen. Before the retiring
            // below, whose early return would otherwise skip it.
            this.RefreshSourceSwitchNotice();

            bool refreshed = false;

            try
            {
                List<SubmissionReceipt> receipts = SubmissionReceiptStore.All.ToList();
                string dataRoot = DataManager.DataRoot;
                string draftsRoot = DraftManager.DraftsRoot;

                // Copied here, on the UI thread: the search runs on the pool. A receipt names its
                // board by id, and these are what that id is matched against - the PUBLISHED boards
                // CRT lists: a draft is only retired against a published board the contributor can
                // open instead (see DraftRetirement's header). Neither a draft-only board nor a
                // _UserContribution board, whose file in Data/ is the contributor's own copy - that
                // one retired a just-submitted draft against itself (2026-09-27).
                List<string> excelDataFiles = DataManager.PublishedExcelDataFiles();

                // Which drafts are draft-only boards: retiring one removes a whole entry from the
                // hardware and board lists, not just a draft.
                var draftOnly = new HashSet<string>(
                    DataManager.HardwareBoards.Where(entry => entry.IsDraftOnly).Select(entry => entry.ExcelDataFile),
                    StringComparer.OrdinalIgnoreCase);

                IReadOnlyList<RetirableDraft> candidates = await PublishedDraftRetirer.FindAsync(receipts, dataRoot, draftsRoot, excelDataFiles);

                if (candidates.Count > 0)
                {
                    DraftRetirementOutcome outcome = PublishedDraftRetirer.Retire(
                        candidates,
                        // Each draft is named by its WORKBOOK path (RetirableDraft.ExcelDataFile),
                        // never by the receipt's board id - passing the id here is the mix-up that
                        // kept every published draft on screen until 2026-09-25.
                        // A draft whose change is not in its file yet - the table's, or another
                        // editor's whose save could not be made - stays (DraftSession). So does one with
                        // anything open on it (code review, 2026-11-02): text being typed there has not
                        // been handed over, so nothing says it is unsaved. A later check retires it.
                        isInUse: this.TabDrafts.IsDraftInUse,
                        discard: excelDataFile =>
                        {
                            this.TabDrafts.ForgetLookAtDraftGoing(excelDataFile);

                            return DraftManager.DiscardDraft(excelDataFile);
                        },
                        afterDiscard: DataManager.ClearBoardCache);

                    // A draft retired, or part-way, is a change worth drawing, whatever the caller asked.
                    // One found and held is none (code review, 2026-11-02): it stays found at every minute
                    // check while it is held, and each drew every row again - what the 2026-10-04 rule stopped.
                    if (outcome.Touched.Count > 0)
                    {
                        refreshDraftsTab = true;
                    }

                    // A NEW board's draft retired (2026-09-25): its draft-only entry is gone, and the
                    // published board the master lists takes its place in the lists - the same
                    // refresh a manual discard does (TabDrafts.DiscardConfirmed).
                    if (outcome.Touched.Any(draftOnly.Contains))
                    {
                        DataManager.RefreshDraftOnlyBoards();
                        this.RefreshHardwareAndBoardSelectionsAfterDraftChange();
                    }

                    HardwareBoardEntry? current = this.GetCurrentBoardEntry();

                    if (current is not null
                        && outcome.Touched.Contains(current.ExcelDataFile, StringComparer.OrdinalIgnoreCase))
                    {
                        // Also refreshes the Drafts tab - see ReloadCurrentBoardFromDisk.
                        this.ReloadCurrentBoardFromDisk(string.Empty);
                        refreshed = true;
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not retire published drafts: [{ex.Message}]");
            }

            if (refreshed || !refreshDraftsTab)
            {
                return;
            }

            // Guarded like the block above, and for the same reason: on the launch path this Task
            // is started and discarded, so anything escaping here would fault it unobserved. The
            // refresh runs whether or not retirement worked - it is also what shows the badge for a
            // maintainer's reply the status check just brought down.
            try
            {
                this.ApplyContributeTabState();
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not refresh the Contribute tab after checking for retirable drafts: [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // Tracks the window's position in Normal state and schedules a debounced save.
        // ###########################################################################################
        private void OnWindowPositionChanged(object? sender, PixelPointEventArgs e)
        {
            if (!this._windowPlacementReady)
                return;

            if (this.WindowState == Avalonia.Controls.WindowState.Normal)
            {
                this._restorePosition = e.Point;
                this.ScheduleWindowPlacementSave();
            }
        }

        // ###########################################################################################
        // Tracks the window's size in Normal state and schedules a debounced save.
        // ###########################################################################################
        private void OnWindowSizeChanged(object? sender, SizeChangedEventArgs e)
        {
            if (!this._windowPlacementReady)
                return;

            if (this.WindowState == Avalonia.Controls.WindowState.Normal)
            {
                this._restoreWidth = e.NewSize.Width;
                this._restoreHeight = e.NewSize.Height;
                this.ScheduleWindowPlacementSave();
            }
        }

        // ###########################################################################################
        // Resets and starts a 500 ms debounce timer;
        // ###########################################################################################
        private void ScheduleWindowPlacementSave()
        {
            if (this._windowPlacementSaveTimer == null)
            {
                this._windowPlacementSaveTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
                this._windowPlacementSaveTimer.Tick += (s, e) =>
                {
                    this._windowPlacementSaveTimer.Stop();
                    this.CommitWindowPlacement();
                };
            }

            this._windowPlacementSaveTimer.Stop();
            this._windowPlacementSaveTimer.Start();
        }

        // ###########################################################################################
        // Captures the current window state and screen, then persists to settings.
        // ###########################################################################################
        private void CommitWindowPlacement()
        {
            var state = this.WindowState == Avalonia.Controls.WindowState.Minimized
                ? Avalonia.Controls.WindowState.Normal
                : this.WindowState;

            double scaling = this.RenderScaling > 0 ? this.RenderScaling : 1.0;
            double w = this.Bounds.Width > 0 ? this.Bounds.Width : this._restoreWidth;
            double h = this.Bounds.Height > 0 ? this.Bounds.Height : this._restoreHeight;

            int centerX = this.Position.X + (int)((w * scaling) / 2);
            int centerY = this.Position.Y + (int)((h * scaling) / 2);

            var screen = this.Screens.All.FirstOrDefault(s =>
                centerX >= s.Bounds.X &&
                centerY >= s.Bounds.Y &&
                centerX < s.Bounds.X + s.Bounds.Width &&
                centerY < s.Bounds.Y + s.Bounds.Height)
                ?? this.Screens.Primary;

            UserSettings.SaveWindowPlacement(
                state.ToString(),
                this._restoreWidth,
                this._restoreHeight,
                this._restorePosition.X,
                this._restorePosition.Y,
                screen?.Bounds.X ?? 0,
                screen?.Bounds.Y ?? 0,
                screen?.Bounds.Width ?? 1920,
                screen?.Bounds.Height ?? 1080,
                screen?.Scaling ?? 1.0);
        }

        // ###########################################################################################
        // Whether a click should send keyboard focus back to the always-on component filter on the
        // left. That filter is meant to catch typing wherever the user happens to be, so every
        // pointer release pulls focus back to it - EXCEPT where a tab needs the keyboard itself.
        //
        // Extracted from the pointer-release handler (2026-09-24) so the rule can be tested; the
        // conditions are the handler's own, unchanged, plus the Contribute tab below.
        //
        // *** THE CONTRIBUTE TAB OWNS THE KEYBOARD WHILE IT IS SHOWN. *** A click on a grid cell of
        // its table focuses the GRID, not a text box, so the "another TextBox holds focus" check
        // below does not cover it: focus went straight back to the filter, and typing into the
        // selected cell landed in the component filter instead (reported by the project owner).
        // ###########################################################################################
        internal bool ShouldReturnFocusToComponentSearch()
        {
            // Do not steal focus while the schematics label editor is active
            if (this.TabSchematicsControl.IsLabelEditorActive)
            {
                return false;
            }

            // Nor while an introduction tour shows: it holds the keyboard on its own buttons, so no key reaches a control
            // under it (Main/TourOverlay; code review, 2026-11-12).
            if (this.TourOverlay.IsShowing)
            {
                return false;
            }

            // Do not steal focus if we are on tabs that utilize text inputs
            var selectedTab = this.MainTabControl?.SelectedItem as TabItem;

            // The "Workbooks" tab (TabWorkbooks) has its own priority focus ("Find a previous repair"),
            // set on tab entry by OnMainTabControlSelectionChanged - see FocusSearchBox's
            // comment for why the global steal has to back off here, not just once but on
            // every pointer release while this tab is showing. Every tab is asked by its TabItem, never
            // its header: "Workbooks" was renamed (2026-11-06), and "Feedback" and "Configuration" were
            // still compared as text (code review, 2026-11-08).
            if (ReferenceEquals(selectedTab, this.FeedbackTabItem) ||
                ReferenceEquals(selectedTab, this.ConfigurationTabItem) ||
                ReferenceEquals(selectedTab, this.WorkbooksTabItem))
            {
                return false;
            }

            // The Contribute tab owns the keyboard too (CRT 4.0 step 2): its table and its boxes. The filter
            // is one click away there, narrowing the list it picks components in (Main.ContributeLists.cs).
            if (ReferenceEquals(selectedTab, this.ContributeTabItem))
            {
                return false;
            }

            // The Maintainer tab owns the keyboard whenever it is shown, not only while its table
            // is open: its sign-in panel has the password box, its decision bar a comment box and
            // its Boards screen an invitation address - and the component filter it would steal
            // focus for is hidden with the sidebar anyway (Main.Maintainer.cs).
            if (ReferenceEquals(selectedTab, this.MaintainerTabItem))
            {
                return false;
            }

            // Avoid stealing focus if another TextBox currently holds it naturally
            var focusedElement = TopLevel.GetTopLevel(this)?.FocusManager?.GetFocusedElement();
            if (focusedElement is global::Avalonia.Controls.TextBox && focusedElement != this.ComponentSearchTextBox)
            {
                return false;
            }

            return this.ComponentSearchTextBox != null && !this.ComponentSearchTextBox.IsFocused;
        }

        // ###########################################################################################
        // Stops any pending debounce timer and does a final synchronous save on close.
        // ###########################################################################################
        private void OnWindowClosing(object? sender, WindowClosingEventArgs e)
        {
            // ###########################################################################################
            // *** UNSAVED EDITS IN THE DRAFTS TAB'S TABLE STOP THE EXIT UNTIL ANSWERED (2026-09-24). ***
            //
            // They live only in memory until "Save changes", so quitting would lose them without a
            // word. The close is cancelled, the Drafts tab is brought forward (so a refused save's
            // reason is on screen, not behind another tab), and the prompt is asked from there; a
            // Save that goes through or a Discard then closes for real.
            //
            // It sits FIRST, before the e.Cancel guard below, because it is the thing that cancels -
            // and the shutdown flag after that guard must not be set for a close that did not
            // happen (see the comment on it).
            // ###########################################################################################
            // The Maintainer tab's table is asked about the same way, straight after the Drafts
            // tab's (2026-09-29) - in ONE posted continuation, so a single settled flag covers both
            // and an answer to the first is not asked again by a second round.
            // Both tables commit a cell still being typed in before they are asked (code review,
            // 2026-10-13) - each is asked, so neither is skipped by the other's answer.
            bool draftsUnsaved = this.TabDrafts.CommitCellsAndHasUnsavedTableEdits();
            bool maintainerUnsaved = this.TabMaintainer.CommitCellsAndHasUnsavedTableEdits();

            if (!this._unsavedTableEditsSettledForExit && (draftsUnsaved || maintainerUnsaved))
            {
                e.Cancel = true;

                Dispatcher.UIThread.Post(async () =>
                {
                    // An async lambda posted is "async void": guarded like the handlers (code review,
                    // 2026-10-13) - a failure here leaves CRT open, which is what the user had anyway.
                    try
                    {
                        if (!await this.ConfirmLeavingTablesAsync())
                        {
                            return;
                        }

                        this._unsavedTableEditsSettledForExit = true;
                        this.Close();
                    }
                    catch (Exception ex)
                    {
                        Logger.Critical($"Asking about unsaved table edits on the way out failed - [{ex}]");
                    }
                });

                return;
            }

            // ###########################################################################################
            // *** A ROUND OF DEEP CAPTURES PUTS THE OSCILLOSCOPE BACK BEFORE CRT GOES (2026-12-06). *** "Capture from oscilloscope
            // pin-by-pin" keeps the oscilloscope's memory deep from pin to pin and puts it back as the round ends - which, started as
            // its window closed with CRT, never finished: the owner's DS2202A was left at 1.4M, its screen ghosting. The close waits for
            // it (at most TabOscilloscope.PutBackOnLeavingWithin), then goes ahead.
            // ###########################################################################################
            if (!e.Cancel && !this._oscilloscopePutBackForExit && this.TabOscilloscope.HoldsDeepRun)
            {
                e.Cancel = true;

                Dispatcher.UIThread.Post(async () =>
                {
                    try
                    {
                        await this.PutOscilloscopeBackAsync();
                    }
                    catch (Exception ex)
                    {
                        Logger.Warning($"The oscilloscope could not be put back on the way out - [{ex.Message}]");
                    }

                    this._oscilloscopePutBackForExit = true;
                    this.Close();
                });

                return;
            }

            // Set before anything closes, but only once the close is known to be going ahead: the
            // detached thumbnails window is owned by this one, so Avalonia closes it as part of
            // this shutdown and its Closed handler would otherwise read that as the user dismissing
            // it and turn the setting off - losing the preference on every single exit.
            //
            // The Cancel check matters because this flag is never cleared again. Nothing cancels a
            // close today, but a later confirm-on-exit prompt would leave the flag stuck true for
            // the rest of the session, and the detached window's own OS close button would then
            // silently skip unticking the setting and re-embedding the strip - thumbnails gone from
            // both the tab and the window, with the checkbox still ticked.
            if (e.Cancel)
                return;

            this._isApplicationShuttingDown = true;

            this.TabDrafts.LetGoOfUntouchedDraftOnQuit();

            if (this._schematicsFullscreenWindow != null)
            {
                this._schematicsFullscreenWindow.Close();
            }

            this._blinkSelectedTimer?.Stop();
            this._componentSearchDebounceTimer?.Stop();
            this._windowPlacementSaveTimer?.Stop();
            this.CommitWindowPlacement();
        }

        // ###########################################################################################
        // "Capture from oscilloscope pin-by-pin" closed - its round over - and the oscilloscope put back as that round found it, waited
        // for: before CRT quits, and before an update's restart (BeforeUpdateRestartAsync).
        // ###########################################################################################
        internal async Task PutOscilloscopeBackAsync()
        {
            this.TabDrafts.CloseBaselineCaptureWindow();
            await this.TabOscilloscope.PutBackDeepRunAsync();
        }

        // ###########################################################################################
        // Unsaved edits in the Drafts tab's table, then in the Maintainer tab's - each tab brought
        // forward and asked. True when CRT may go: nothing unsaved, or every one saved or discarded.
        //
        // *** THE DRAFTS TAB'S TABLE SAVES FIRST (CRT 4.0 step 1, 2026-10-25). *** A draft saves itself
        // a second after a change, so whatever still waits is saved here; the tab is brought forward
        // and asks only when that save could not be made.
        //
        // *** QUITTING AND INSTALLING AN UPDATE BOTH ASK (code review, 2026-10-09). *** Installing
        // restarts CRT through Velopack's ApplyUpdatesAndRestart, which exits the process without a
        // Closing event - so OnWindowClosing never asked, and the "CRT has to be updated" overlay's
        // Install threw away a table it had itself made unreachable (InstallPendingUpdateAsync).
        // ###########################################################################################
        internal async Task<bool> ConfirmLeavingTablesAsync()
        {
            // Captures "Capture from oscilloscope pin-by-pin" holds not yet set as baselines call the leaving off, its window asking about
            // them (code review, 2026-11-22) - installing an update restarts with no Closing event for that window to ask in. Quitting is
            // called off by the window itself, asked before CRT's own Closing.
            if (this.TabDrafts.KeepsWaitingCaptures())
            {
                return false;
            }

            // A cell still being typed in counts (code review, 2026-10-13) - committed first.
            if (this.TabDrafts.CommitCellsAndHasUnsavedTableEdits() && !await this.TabDrafts.SaveDraftEditorsNowAsync())
            {
                if (this.ContributeTabItem != null && this.MainTabControl != null)
                {
                    this.MainTabControl.SelectedItem = this.ContributeTabItem;
                }

                if (!await this.TabDrafts.ConfirmLeavingTableAsync(this))
                {
                    return false;
                }
            }

            return await this.ConfirmLeavingMaintainerTableAsync();
        }

        // ###########################################################################################
        // Forces the entire application (and all its sub-windows) to shut down once the main window
        // has successfully completed its closing sequence.
        // ###########################################################################################
        private void OnWindowClosed(object? sender, EventArgs e)
        {
            UserSettings.CheckDataOnLaunchChanged -= this.OnCheckDataOnLaunchSettingChanged;
            UserSettings.WorkbooksScopeChanged -= this.OnWorkbooksScopeSettingChanged;
            UserSettings.DeviceSortingChanged -= this.OnWorkbooksScopeSettingChanged;
            UserSettings.WorklogCurrencyChanged -= this.OnWorklogCurrencySettingChanged;
            this.StopAppUpdateRequiredChecks();

            if (Application.Current?.ApplicationLifetime is Avalonia.Controls.ApplicationLifetimes.IClassicDesktopStyleApplicationLifetime desktop)
            {
                Dispatcher.UIThread.Post(() =>
                {
                    desktop.Shutdown();
                });
            }
        }

        // ###########################################################################################
        // Populates About tab fields and loads changelog content from embedded assets.
        // ###########################################################################################
        private void PopulateAboutTab(Assembly assembly, string? versionString)
        {
            this.TabAbout.InitializeAbout(assembly, versionString);
        }

        // ###########################################################################################
        // Opens a validated external target through the shared launcher.
        //
        // Routed through ExternalTargetLauncher rather than calling Process.Start here, so that every
        // outward link in the app passes the same scheme check - ShellExecute runs whatever it is
        // handed, and a single unguarded call is all it takes for that to matter later. The launcher
        // already logs both a refusal and a failed start, so there is nothing to catch at this level.
        // ###########################################################################################
        private static void OpenUrl(string url)
        {
            ExternalTargetLauncher.OpenOrSay(url);
        }
    }
}
