using Avalonia;
using Avalonia.Controls;
using Avalonia.Data;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Theming;
using Handlers.Tours;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    public partial class TabConfiguration : UserControl
    {
        private bool thisSuppressCheckDataOnLaunchChanged;
        private bool thisSuppressDetachCheckBoxChanged;
        private Main? thisMainWindow;
        private List<ConfigurationCatalogueTree.Row> thisCatalogueHardwareRows = new();

        // ###########################################################################################
        // What "Usage statistics" says under its check box, "Fun facts" a link to that page (owner request, 2026-12-13: "Data
        // collected is anonymous and cannot be traced back to you as an individual person. It will be used solely for the Fun
        // facts web page ... (do rephrase this, if you think you can make it sound better)"; its last sentence the owner's own,
        // "I would appreciate ..."). What is sent and what is kept is the Wiki page's, behind "Learn more" - and the tour's.
        // *** NOT "ONLY" THE Fun facts PAGE (code review, 2026-12-14). *** A board's views also make its "Statistics" on the
        // "Maintainer" tab (BoardOverviewFlow), as the Wiki page says - a sentence saying "only" told a user less than is so.
        // ###########################################################################################
        internal static readonly IReadOnlyList<(string Text, string? Url)> UsageStatisticsTextParts =
        [
            ("The data is anonymous and cannot be traced back to you. It is used for the ", null),
            ("Fun facts", AppConfig.FunFactsPageUrl),
            (" web page, which shows how much CRT is used and in which countries, and to show the maintainers of each board how much it is used. Seeing this is a big motivation for me to keep working on CRT, so if you can, then I would appreciate it if you would leave it checked 🙏", null),
        ];

        public TabConfiguration()
        {
            this.InitializeComponent();

            // The tours' own name for it, written once (code review, 2026-11-12: the markup said it a second time).
            this.TakeToursAgainButton.Content = TourWording.TakeAgainButton;

            // "Usage statistics"'s text, the "Fun facts" page linked in it - and, in an alpha or a beta, that its statistics go to
            // the test server instead (owner decision, 2026-12-14).
            TextLinkRenderer.ApplyParts(this.SendUsageStatisticsText, UsageStatisticsTextParts);
            this.SendUsageStatisticsTestServerNote.Text = Handlers.Online.ContributionServer.UsageStatisticsNote;
            this.SendUsageStatisticsTestServerNote.IsVisible = AppConfig.UsesTestServer;

            this.ApplyCatalogueSplitterWidth();
            this.WireCatalogueSplitterPersistence();

            // Initialize configuration checkboxes — subscribe after setting initial values
            // to avoid triggering redundant saves during startup
            this.CheckVersionOnLaunchCheckBox.IsChecked = UserSettings.CheckVersionOnLaunch;
            this.CheckDataOnLaunchCheckBox.IsChecked = UserSettings.CheckDataOnLaunch;
            this.AllowDeletionOfOrphanAndNonUsedFilesCheckBox.IsChecked =
                UserSettings.AllowDeletionOfOrphanAndNonUsedFiles;
            this.ShowDevelopmentVersionNotificationCheckBox.IsChecked = UserSettings.ShowDevelopmentVersionNotification;
            this.AllowAlphaVersionNotificationCheckBox.IsChecked = UserSettings.AllowAlphaVersionNotification;
            this.MultipleInstancesForComponentPopupCheckBox.IsChecked = UserSettings.MultipleInstancesForComponentPopup;
            this.DetachPinoutCheckBox.IsChecked = UserSettings.DetachPinoutInComponentPopup;
            this.DetachSchematicsThumbnailsCheckBox.IsChecked = UserSettings.DetachSchematicsThumbnails;
            this.RememberThumbnailWindowSettingsPerBoardCheckBox.IsChecked = UserSettings.RememberThumbnailWindowSettingsPerBoard;
            this.UpdateRememberThumbnailWindowSettingsPerBoardCheckBoxState();
            this.EnableNetworkConnectedOscilloscopeTabCheckBox.IsChecked = UserSettings.EnableNetworkConnectedOscilloscopeTab;
            this.UpdateOscilloscopeFolderButton();
            this.EnableMiniproExperimentalModeCheckBox.IsChecked = UserSettings.EnableMiniproExperimentalMode;
            this.EnableMiniproExperimentalDemoModeCheckBox.IsChecked = UserSettings.EnableMiniproExperimentalDemoMode;
            this.UpdateEnableMiniproExperimentalDemoModeCheckBoxState();
            this.EnableWorklogCheckBox.IsChecked = UserSettings.EnableWorklog;
            this.EnableMaintainerTabCheckBox.IsChecked = UserSettings.EnableMaintainerTab;
            this.ShowMaintainerTabOnlyWhenWorkWaitingCheckBox.IsChecked = UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting;
            this.ViewOfficialPublishedOnlyCheckBox.IsChecked = UserSettings.ViewOfficialPublishedOnly;
            this.SendUsageStatisticsCheckBox.IsChecked = UserSettings.SendUsageStatistics;

            string scope = UserSettings.WorkbooksScope;
            this.WorkbooksScopeAllBoardsRadioButton.IsChecked = scope == MyDevicesScope.AllBoards;
            this.WorkbooksScopeCurrentHardwareRadioButton.IsChecked = scope == MyDevicesScope.CurrentHardware;
            this.WorkbooksScopeCurrentBoardRadioButton.IsChecked = scope == MyDevicesScope.CurrentBoard;

            string sorting = UserSettings.DeviceSorting;
            this.DeviceSortingByNameRadioButton.IsChecked = sorting == OwnedDeviceSorting.ByName;
            this.DeviceSortingByHardwareBoardNameRadioButton.IsChecked = sorting == OwnedDeviceSorting.ByHardwareBoardName;
            this.DeviceSortingManualRadioButton.IsChecked = sorting == OwnedDeviceSorting.Manual;

            this.PopulateWorklogCurrencyComboBox();

            this.EnableMiniproExperimentalDemoModeCheckBox.IsCheckedChanged += this.OnEnableMiniproExperimentalDemoModeChanged;

            this.DownloadRecordingsCheckBox.IsChecked = UserSettings.DownloadOscilloscopeRecordings;
            this.UpdateAllowDeletionOfOrphanAndNonUsedFilesCheckBoxState();

            this.DownloadDataFromTestSourceCheckBox.IsVisible = true;
            this.DownloadDataFromTestSourceCheckBox.IsChecked = UserSettings.DownloadDataFromTestSource;
            this.UpdateDownloadDataFromTestSourceCheckBoxState();
            this.UpdateShowMaintainerTabOnlyWhenWorkWaitingCheckBoxState();

            this.CheckVersionOnLaunchCheckBox.IsCheckedChanged += this.OnCheckVersionOnLaunchChanged;
            this.CheckDataOnLaunchCheckBox.IsCheckedChanged += this.OnCheckDataOnLaunchChanged;
            this.AllowDeletionOfOrphanAndNonUsedFilesCheckBox.IsCheckedChanged += this.OnAllowDeletionOfOrphanAndNonUsedFilesChanged;
            this.DownloadRecordingsCheckBox.IsCheckedChanged += this.OnDownloadRecordingsChanged;
            this.DownloadDataFromTestSourceCheckBox.IsCheckedChanged += this.OnDownloadDataFromTestSourceChanged;
            this.ShowDevelopmentVersionNotificationCheckBox.IsCheckedChanged += this.OnShowDevelopmentVersionNotificationChanged;
            this.AllowAlphaVersionNotificationCheckBox.IsCheckedChanged += this.OnAllowAlphaVersionNotificationChanged;
            this.MultipleInstancesForComponentPopupCheckBox.IsCheckedChanged += this.OnMultipleInstancesForComponentPopupChanged;
            this.DetachPinoutCheckBox.IsCheckedChanged += (_, _) => UserSettings.DetachPinoutInComponentPopup = this.DetachPinoutCheckBox.IsChecked == true;
            this.DetachSchematicsThumbnailsCheckBox.IsCheckedChanged += this.OnDetachSchematicsThumbnailsChanged;
            this.RememberThumbnailWindowSettingsPerBoardCheckBox.IsCheckedChanged += this.OnRememberThumbnailWindowSettingsPerBoardChanged;
            this.EnableNetworkConnectedOscilloscopeTabCheckBox.IsCheckedChanged += this.OnEnableNetworkConnectedOscilloscopeTabChanged;
            this.EnableMiniproExperimentalModeCheckBox.IsCheckedChanged += this.OnEnableMiniproExperimentalModeChanged;
            this.EnableWorklogCheckBox.IsCheckedChanged += this.OnEnableWorklogChanged;
            this.EnableMaintainerTabCheckBox.IsCheckedChanged += this.OnEnableMaintainerTabChanged;
            this.ShowMaintainerTabOnlyWhenWorkWaitingCheckBox.IsCheckedChanged += this.OnShowMaintainerTabOnlyWhenWorkWaitingChanged;
            this.ViewOfficialPublishedOnlyCheckBox.IsCheckedChanged += this.OnViewOfficialPublishedOnlyChanged;
            this.SendUsageStatisticsCheckBox.IsCheckedChanged += this.OnSendUsageStatisticsChanged;
            this.WorkbooksScopeAllBoardsRadioButton.IsCheckedChanged += this.OnWorkbooksScopeChanged;
            this.WorkbooksScopeCurrentHardwareRadioButton.IsCheckedChanged += this.OnWorkbooksScopeChanged;
            this.WorkbooksScopeCurrentBoardRadioButton.IsCheckedChanged += this.OnWorkbooksScopeChanged;
            this.DeviceSortingByNameRadioButton.IsCheckedChanged += this.OnDeviceSortingChanged;
            this.DeviceSortingByHardwareBoardNameRadioButton.IsCheckedChanged += this.OnDeviceSortingChanged;
            this.DeviceSortingManualRadioButton.IsCheckedChanged += this.OnDeviceSortingChanged;
            this.WorklogCurrencyComboBox.SelectionChanged += this.OnWorklogCurrencySelectionChanged;
        }

        // ###########################################################################################
        // Hands the tab its Main. Called from Main's constructor alongside the other tabs' own
        // Initialize(this) calls.
        //
        // *** THE CATALOGUE TREE IS BUILT WHEN THE TAB IS FIRST SHOWN, NOT HERE (code review,
        // 2026-10-13). *** Its schematic rows need every board's workbook, and building it here
        // parsed EVERY board workbook at launch - for a tab most launches never open. Nothing else
        // needs the tree: what the catalogue hides is read from the settings
        // (UserSettings.CatalogueUncheckedKeysSnapshot - Main.ApplyCatalogueVisibility and the
        // board load), so hidden boards and images stay hidden from the first paint.
        // ###########################################################################################
        internal void Initialize(Main mainWindow)
        {
            this.thisMainWindow = mainWindow;
        }

        // Whether the catalogue tree has been asked for - once, and again after the boards CRT lists changed (CatalogueChanged).
        private bool thisCatalogueTreeRequested;

        // The latest build asked for: an earlier one ending after it is dropped, never put over it.
        private int thisCatalogueBuild;

        // ###########################################################################################
        // *** THE BOARDS CRT LISTS CHANGED - A DATA CHECK BROUGHT A NEW MAIN FILE, A BOARD WAS MADE OR RENAMED (code review,
        // 2026-12-07). *** The tree was built once a run, so a board that came since had no row to hide it by until CRT was
        // started again. Built again now while the tab is shown, else the next time it is.
        // ###########################################################################################
        internal void CatalogueChanged()
        {
            this.thisCatalogueTreeRequested = false;

            if (TopLevel.GetTopLevel(this) is not null)
            {
                this.EnsureCatalogueTreeBuilt();
            }
        }

        internal bool IsCatalogueTreeRequestedForTests => this.thisCatalogueTreeRequested;

        // The boards the tree lists, by key - for a test.
        internal IEnumerable<string> CatalogueBoardKeysForTests => this.thisCatalogueHardwareRows.SelectMany(row => row.Children).Select(row => row.Key);

        protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
        {
            base.OnAttachedToVisualTree(e);
            this.ShowSendUsageStatisticsAsItIs();
            this.EnsureCatalogueTreeBuilt();
        }

        // ###########################################################################################
        // "Send anonymous usage statistics" as the setting is NOW, each time the tab is shown (code review loop, 2026-12-12, round
        // 5): unchecked in another copy of CRT on this computer, the setting is taken here too (OnlineServices' daily look,
        // UserSettings.TakeUsageStatisticsUnchecked), and the box - read as the tab was made - still showed it checked. Set with its
        // handler off: showing the setting changes nothing.
        // ###########################################################################################
        private void ShowSendUsageStatisticsAsItIs()
        {
            bool sends = UserSettings.SendUsageStatistics;

            if (this.SendUsageStatisticsCheckBox.IsChecked == sends)
            {
                return;
            }

            this.SendUsageStatisticsCheckBox.IsCheckedChanged -= this.OnSendUsageStatisticsChanged;
            this.SendUsageStatisticsCheckBox.IsChecked = sends;
            this.SendUsageStatisticsCheckBox.IsCheckedChanged += this.OnSendUsageStatisticsChanged;
        }

        // ###########################################################################################
        // Builds the hardware/board/schematic visibility tree the first time it is wanted - the tab
        // shown. Asynchronous: each board's schematic list is read from its workbook, and the tree
        // is dropped in once they all are.
        // ###########################################################################################
        internal void EnsureCatalogueTreeBuilt()
        {
            if (this.thisCatalogueTreeRequested)
            {
                return;
            }

            this.thisCatalogueTreeRequested = true;
            _ = this.BuildCatalogueTreeGuardedAsync();
        }

        private async Task BuildCatalogueTreeGuardedAsync()
        {
            try
            {
                await this.BuildCatalogueTreeAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"Building the Configuration tab's catalogue failed: [{ex}]");
            }
        }

        private async Task BuildCatalogueTreeAsync()
        {
            int build = ++this.thisCatalogueBuild;
            var hardwareBoards = DataManager.HardwareBoards.ToList();
            var schematicsByBoardKey = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            foreach (var entry in hardwareBoards)
            {
                if (string.IsNullOrWhiteSpace(entry.ExcelDataFile))
                {
                    continue;
                }

                // Its schematic images' names alone, off the UI thread (DataManager.ReadSchematicNamesAsync, 2026-11-16) -
                // not the whole board through LoadBoardDataAsync, which kept every board read, compared each drafted
                // one with its published copy, and wrote the board on screen's draft facts for another board.
                List<string>? schematicNames = await DataManager.ReadSchematicNamesAsync(entry);
                if (schematicNames == null)
                {
                    continue;
                }

                string boardKey = $"{entry.HardwareName}|{entry.BoardName}";
                schematicsByBoardKey[boardKey] = schematicNames;
            }

            if (build != this.thisCatalogueBuild)
            {
                return;
            }

            var result = ConfigurationCatalogueTree.Build(
                hardwareBoards,
                schematicsByBoardKey,
                UserSettings.CatalogueUncheckedKeysSnapshot,
                UserSettings.CatalogueCollapsedKeysSnapshot,
                this.OnCatalogueCheckedChanged,
                this.OnCatalogueCollapsedChanged);

            this.thisCatalogueHardwareRows = result.HardwareRows;
            this.CatalogueTreePanel.Children.Clear();
            this.CatalogueTreePanel.Children.Add(result.RootControl);
        }

        // ###########################################################################################
        // Persists a tree row's checked state, refreshes which rows are enabled (children of an
        // unchecked row are disabled, not erased - their own IsChecked stays untouched), re-applies
        // the IndianRed "unchecked and active" label colour (an ancestor toggling can change whether
        // a DESCENDANT counts as active, so this must re-run on every checkbox change, not just the
        // row that was clicked), and asks Main to re-filter the Hardware/Board drop-downs and
        // schematic thumbnails immediately.
        // ###########################################################################################
        private void OnCatalogueCheckedChanged(string key, bool isChecked)
        {
            UserSettings.SetCatalogueKeyChecked(key, isChecked);
            var uncheckedKeys = UserSettings.CatalogueUncheckedKeysSnapshot;
            ConfigurationCatalogueTree.ApplyEnabledState(this.thisCatalogueHardwareRows, uncheckedKeys);
            ConfigurationCatalogueTree.ApplyAlertState(this.thisCatalogueHardwareRows, uncheckedKeys);

            // The key is passed on so Main can act narrowly: a schematic toggle never changes a
            // drop-down, and a hardware/board toggle only needs the drop-downs rebuilt when their
            // contents actually change - see Main.ApplyCatalogueVisibility for why rebuilding them
            // unconditionally cost a full board reload per checkbox click.
            (this.thisMainWindow ?? TopLevel.GetTopLevel(this) as Main)?.ApplyCatalogueVisibility(key);
        }

        // ###########################################################################################
        // Persists a tree row's collapsed state and re-applies show/hide across the tree. Purely a
        // display concern - unlike a checkbox change, it never changes what the rest of the app
        // shows, so it does not call into Main.
        // ###########################################################################################
        private void OnCatalogueCollapsedChanged(string key, bool isCollapsed)
        {
            UserSettings.SetCatalogueKeyCollapsed(key, isCollapsed);
            ConfigurationCatalogueTree.ApplyCollapsedState(this.thisCatalogueHardwareRows, UserSettings.CatalogueCollapsedKeysSnapshot);
        }

        // ###########################################################################################
        // Restores the catalogue panel's saved width, clamped so a width saved on a large monitor
        // cannot restore off-screen on a small one - same reasoning as TabWorkbooks.ClampPanelWidth.
        // ###########################################################################################
        // Must not be BELOW the catalogue column's own MinWidth in the markup, or a restored width
        // is silently widened back by the layout and saved back differently than it was stored.
        private const double MinimumCataloguePanelWidth = 200.0;
        private const double MaximumCataloguePanelWidth = 900.0;

        private static double ClampCataloguePanelWidth(double width) =>
            double.IsNaN(width) || width < MinimumCataloguePanelWidth
                ? MinimumCataloguePanelWidth
                : Math.Min(width, MaximumCataloguePanelWidth);

        private void ApplyCatalogueSplitterWidth()
        {
            this.RootSplitGrid.ColumnDefinitions[2].Width =
                new GridLength(ClampCataloguePanelWidth(UserSettings.ConfigurationCataloguePanelWidth));
        }

        // Test seam: re-applies the saved splitter width without going through the constructor.
        internal void ApplyCatalogueSplitterWidthForTests() => this.ApplyCatalogueSplitterWidth();

        // Test seam: the catalogue panel column's current width in device-independent pixels.
        internal double CataloguePanelColumnWidthForTests => this.RootSplitGrid.ColumnDefinitions[2].Width.Value;

        // Test seam: the split's total DECLARED minimum width - both columns' MinWidth plus the
        // fixed splitter between them. Nothing on this tab scrolls horizontally, so this figure
        // has to fit inside the narrowest width the tab can ever be given or the catalogue panel
        // is clipped with no way to reach it.
        internal double SplitMinimumWidthForTests =>
            this.RootSplitGrid.ColumnDefinitions[0].MinWidth +
            this.RootSplitGrid.ColumnDefinitions[1].Width.Value +
            this.RootSplitGrid.ColumnDefinitions[2].MinWidth;

        // ###########################################################################################
        // GridSplitter marks PointerReleased handled as part of its own drag-completion, so a plain
        // "PointerReleased=..." XAML attribute never fires - must use AddHandler with
        // handledEventsToo: true. Same gotcha documented on TabWorkbooks' own splitters.
        // ###########################################################################################
        private void WireCatalogueSplitterPersistence()
        {
            this.CatalogueSplitter.AddHandler(
                InputElement.PointerReleasedEvent,
                this.OnCatalogueSplitterPointerReleased,
                RoutingStrategies.Bubble,
                handledEventsToo: true);
        }

        private void OnCatalogueSplitterPointerReleased(object? sender, PointerReleasedEventArgs e)
        {
            // Deferred: at the moment PointerReleased fires, the drag has not yet been applied to
            // the column's width, so a synchronous read would save the width from before this drag.
            Dispatcher.UIThread.Post(() =>
                UserSettings.ConfigurationCataloguePanelWidth = this.CataloguePanelBorder.Bounds.Width);
        }

        // ###########################################################################################
        // Keeps the "Download data from BETA source" checkbox enabled only while launch-time data sync
        // is enabled, without changing the stored source preference.
        // ###########################################################################################
        private void UpdateDownloadDataFromTestSourceCheckBoxState()
        {
            bool isCheckDataOnLaunchEnabled = this.CheckDataOnLaunchCheckBox.IsChecked == true;
            this.DownloadDataFromTestSourceCheckBox.IsEnabled = isCheckDataOnLaunchEnabled;
        }

        // ###########################################################################################
        // Persists whether orphan and non-used files may be deleted from the data root.
        // The cleanup can only run when launch-time data synchronization is enabled.
        // ###########################################################################################
        private void OnAllowDeletionOfOrphanAndNonUsedFilesChanged(object? sender, RoutedEventArgs e)
        {
            bool isEnabled = this.AllowDeletionOfOrphanAndNonUsedFilesCheckBox.IsChecked == true;
            UserSettings.AllowDeletionOfOrphanAndNonUsedFiles = isEnabled;

            if (!isEnabled || !UserSettings.CheckDataOnLaunch)
            {
                return;
            }

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ScheduleOrphanAndUnusedFileCleanupIfEnabled();
            }
        }

        // ###########################################################################################
        // Persists whether a data check downloads the boards' oscilloscope recordings (2026-12-02). Checked again, they are
        // asked for at once; unchecked, what is on this computer stays.
        // ###########################################################################################
        private async void OnDownloadRecordingsChanged(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole, as the other "async void" handlers are.
            try
            {
                bool isEnabled = this.DownloadRecordingsCheckBox.IsChecked == true;
                UserSettings.DownloadOscilloscopeRecordings = isEnabled;

                if (isEnabled && UserSettings.CheckDataOnLaunch && TopLevel.GetTopLevel(this) is Main mainWindow)
                {
                    await mainWindow.CheckForDataUpdatesNowAsync();
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnDownloadRecordingsChanged failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Keeps the orphan/non-used file deletion and the recordings' checkbox enabled only while launch-time
        // data sync is enabled, without changing the stored preferences.
        // ###########################################################################################
        private void UpdateAllowDeletionOfOrphanAndNonUsedFilesCheckBoxState()
        {
            bool isCheckDataOnLaunchEnabled = this.CheckDataOnLaunchCheckBox.IsChecked == true;
            this.AllowDeletionOfOrphanAndNonUsedFilesCheckBox.IsEnabled = isCheckDataOnLaunchEnabled;
            this.DownloadRecordingsCheckBox.IsEnabled = isCheckDataOnLaunchEnabled;
        }

        // ###########################################################################################
        // Persists the "Check for new version at launch" preference when the checkbox is toggled.
        // Enabling it also performs the check immediately.
        // ###########################################################################################
        private async void OnCheckVersionOnLaunchChanged(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                bool isEnabled = this.CheckVersionOnLaunchCheckBox.IsChecked == true;
                UserSettings.CheckVersionOnLaunch = isEnabled;

                if (!isEnabled)
                {
                    return;
                }

                if (TopLevel.GetTopLevel(this) is Main mainWindow)
                {
                    await mainWindow.CheckForAppUpdateNowAsync();
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnCheckVersionOnLaunchChanged failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Persists the "Check for new or updated data at launch" preference when the checkbox is
        // toggled. Enabling it also performs the check immediately.
        // ###########################################################################################
        private async void OnCheckDataOnLaunchChanged(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                if (this.thisSuppressCheckDataOnLaunchChanged)
                {
                    return;
                }

                bool isEnabled = this.CheckDataOnLaunchCheckBox.IsChecked == true;
                UserSettings.CheckDataOnLaunch = isEnabled;
                this.UpdateAllowDeletionOfOrphanAndNonUsedFilesCheckBoxState();
                this.UpdateDownloadDataFromTestSourceCheckBoxState();

                // The "try it in BETA" notice names this check box too while it is off (2026-10-03).
                this.thisMainWindow?.RefreshSourceSwitchNotice();

                if (!isEnabled)
                {
                    return;
                }

                if (TopLevel.GetTopLevel(this) is Main mainWindow)
                {
                    await mainWindow.CheckForDataUpdatesNowAsync();
                    mainWindow.ScheduleOrphanAndUnusedFileCleanupIfEnabled();
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnCheckDataOnLaunchChanged failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // Updates the "Check for new or updated data at launch" checkbox from outside this tab
        // without triggering its persistence handler a second time.
        // ###########################################################################################
        public void SetCheckDataOnLaunchCheckBoxValue(bool isChecked)
        {
            this.thisSuppressCheckDataOnLaunchChanged = true;
            this.CheckDataOnLaunchCheckBox.IsChecked = isChecked;
            this.UpdateAllowDeletionOfOrphanAndNonUsedFilesCheckBoxState();
            this.UpdateDownloadDataFromTestSourceCheckBoxState();
            this.thisSuppressCheckDataOnLaunchChanged = false;
        }

        // ###########################################################################################
        // Persists the "Show notification for DEVELOPMENT versions" preference when the checkbox is toggled.
        // ###########################################################################################
        private void OnShowDevelopmentVersionNotificationChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.ShowDevelopmentVersionNotification = this.ShowDevelopmentVersionNotificationCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Persists the "Show notification for ALPHA versions" preference when the checkbox is toggled.
        // ###########################################################################################
        private void OnAllowAlphaVersionNotificationChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.AllowAlphaVersionNotification = this.AllowAlphaVersionNotificationCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Persists the "Enable network connected oscilloscope tab" preference and shows or hides the
        // "Oscilloscope" tab in the main window to match it.
        // ###########################################################################################
        private void OnEnableNetworkConnectedOscilloscopeTabChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.EnableNetworkConnectedOscilloscopeTab =
                this.EnableNetworkConnectedOscilloscopeTabCheckBox.IsChecked == true;

            this.UpdateOscilloscopeFolderButton();

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyOscilloscopeTabVisibility();
            }
        }

        // ###########################################################################################
        // Shows "Open oscilloscope image folder" only while the oscilloscope is enabled (owner
        // request, 2026-10-13) - without it there are no captures to look for.
        // ###########################################################################################
        private void UpdateOscilloscopeFolderButton()
        {
            this.OpenOscilloscopeImagesFolderButton.IsVisible =
                this.EnableNetworkConnectedOscilloscopeTabCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Enables the Minipro demo mode checkbox only while Minipro experimental mode is enabled.
        // ###########################################################################################
        private void UpdateEnableMiniproExperimentalDemoModeCheckBoxState()
        {
            bool isExperimentalModeEnabled = this.EnableMiniproExperimentalModeCheckBox.IsChecked == true;
            this.EnableMiniproExperimentalDemoModeCheckBox.IsEnabled = isExperimentalModeEnabled;
        }

        // ###########################################################################################
        // Opens the help page describing the Workbooks tab, through the shared launcher that every
        // external target in this app goes through - same shape as the MiniPro help below it.
        // ###########################################################################################
        private void OnEnableWorklogHelpClick(object? sender, RoutedEventArgs e)
        {
            string helpUrl = AppConfig.WikiPageUrl(AppConfig.WikiPageWorkbooks);

            ExternalTargetLauncher.OpenOrSay(helpUrl);
        }

        // ###########################################################################################
        // "Send anonymous usage statistics" (owner request, 2026-12-12): the daily check-in and the board views only while checked.
        // Unchecked, the views still waiting to be sent go at once - nothing recorded before is sent after.
        // ###########################################################################################
        private void OnSendUsageStatisticsChanged(object? sender, RoutedEventArgs e)
        {
            bool isEnabled = this.SendUsageStatisticsCheckBox.IsChecked == true;
            UserSettings.SendUsageStatistics = isEnabled;

            if (!isEnabled)
            {
                Handlers.OnlineHandling.BoardViewReporter.ForgetWaiting();
            }
        }

        // The Wiki page saying what CRT sends home and what is kept of it.
        private void OnSendUsageStatisticsHelpClick(object? sender, RoutedEventArgs e) =>
            ExternalTargetLauncher.OpenOrSay(AppConfig.WikiPageUrl(AppConfig.WikiPageInformationCollected));

        // ###########################################################################################
        // Opens the help page describing the Maintainer tab - same shape as the Workbooks help above.
        // ###########################################################################################
        private void OnEnableMaintainerTabHelpClick(object? sender, RoutedEventArgs e)
        {
            string helpUrl = AppConfig.WikiPageUrl(AppConfig.WikiPageMaintainer);

            ExternalTargetLauncher.OpenOrSay(helpUrl);
        }

        // ###########################################################################################
        // Persists "Enable Maintainer tab" and shows or hides the tab to match (2026-09-29). Hiding
        // it neither signs out nor closes its table - Main.Maintainer.cs.
        // ###########################################################################################
        private void OnEnableMaintainerTabChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.EnableMaintainerTab = this.EnableMaintainerTabCheckBox.IsChecked == true;

            this.UpdateShowMaintainerTabOnlyWhenWorkWaitingCheckBoxState();

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyMaintainerTabVisibility();
            }
        }

        // ###########################################################################################
        // Keeps "Hide the Maintainer tab while no work is waiting for me" enabled only while the tab
        // itself is enabled, without changing the stored preference - the same shape as
        // UpdateDownloadDataFromTestSourceCheckBoxState. It narrows that setting, so on its own it
        // decides nothing and a live-looking check box would say otherwise.
        // ###########################################################################################
        private void UpdateShowMaintainerTabOnlyWhenWorkWaitingCheckBoxState()
        {
            this.ShowMaintainerTabOnlyWhenWorkWaitingCheckBox.IsEnabled =
                this.EnableMaintainerTabCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Persists "Hide the Maintainer tab while no work is waiting for me" and re-applies the
        // visibility at once (owner request, 2026-10-01). The rule is MaintainerModes.TabIsShown;
        // this only stores the answer and asks the window to look again.
        // ###########################################################################################
        private void OnShowMaintainerTabOnlyWhenWorkWaitingChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.ShowMaintainerTabOnlyWhenWorkWaiting =
                this.ShowMaintainerTabOnlyWhenWorkWaitingCheckBox.IsChecked == true;

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyMaintainerTabVisibility();
            }
        }

        // ###########################################################################################
        // Opens the help page describing the MiniPro programmer, through the shared launcher that
        // every external target in this app goes through.
        // ###########################################################################################
        private void OnEnableMiniproExperimentalModeHelpClick(object? sender, RoutedEventArgs e)
        {
            string helpUrl = AppConfig.WikiPageUrl(AppConfig.WikiPageMiniPro);

            ExternalTargetLauncher.OpenOrSay(helpUrl);
        }

        // ###########################################################################################
        // Persists the "Enable MiniPro programmer functionality" preference and updates dependent UI.
        // ###########################################################################################
        private void OnEnableMiniproExperimentalModeChanged(object? sender, RoutedEventArgs e)
        {
            bool isEnabled = this.EnableMiniproExperimentalModeCheckBox.IsChecked == true;
            UserSettings.EnableMiniproExperimentalMode = isEnabled;

            if (!isEnabled)
            {
                this.EnableMiniproExperimentalDemoModeCheckBox.IsChecked = false;
                UserSettings.EnableMiniproExperimentalDemoMode = false;
            }

            this.UpdateEnableMiniproExperimentalDemoModeCheckBoxState();
        }

        // ###########################################################################################
        // Persists the "Enable Worklog" preference and shows or hides the worklog bar above the
        // tabs in the main window to match it.
        // ###########################################################################################
        private void OnEnableWorklogChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.EnableWorklog = this.EnableWorklogCheckBox.IsChecked == true;

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyWorklogBarVisibility();
            }
        }

        // ###########################################################################################
        // Opens the help page for "View boards as published online" (owner request, 2026-10-02) -
        // same shape as the Workbooks help above.
        // ###########################################################################################
        private void OnViewOfficialPublishedOnlyHelpClick(object? sender, RoutedEventArgs e)
        {
            string helpUrl = AppConfig.WikiPageUrl(AppConfig.WikiPageViewOnlineSource);

            ExternalTargetLauncher.OpenOrSay(helpUrl);
        }

        // ###########################################################################################
        // Persists "View boards as published online" (named "View boards as officially published"
        // until 2026-10-02, then "View boards as officially coming from online source" until
        // 2026-10-13) and re-runs the current board's load so the change is visible immediately
        // rather than on the next board switch.
        // ###########################################################################################
        private void OnViewOfficialPublishedOnlyChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.ViewOfficialPublishedOnly = this.ViewOfficialPublishedOnlyCheckBox.IsChecked == true;

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyViewOfficialPublishedOnly();
            }
        }

        // ###########################################################################################
        // Persists which scope the "Workbooks" tab's lists use - every device and workbook, the
        // selected hardware's, or only the currently selected board's (MyDevicesScope) - when a radio
        // button is toggled.
        //
        // One click raises IsCheckedChanged TWICE, once for the button being unchecked and once for
        // the one being checked, and BOTH see the same post-transition state. So the SENDER is what
        // decides here: only the button that just became checked writes, and the uncheck is ignored
        // outright. Reading the group's state instead (the previous form) happened to write the same
        // value twice and relied entirely on UserSettings.WorkbooksScope's unchanged-value guard to
        // absorb it - which now matters, because that setter raises WorkbooksScopeChanged and Main
        // rebuilds the whole Workbooks tab off it: a doubled write is a doubled full disk rescan and
        // schematic re-decode per click.
        // ###########################################################################################
        private void OnWorkbooksScopeChanged(object? sender, RoutedEventArgs e)
        {
            if (sender is not RadioButton radioButton || radioButton.IsChecked != true)
            {
                return;
            }

            if (ReferenceEquals(radioButton, this.WorkbooksScopeAllBoardsRadioButton))
            {
                UserSettings.WorkbooksScope = MyDevicesScope.AllBoards;
            }
            else if (ReferenceEquals(radioButton, this.WorkbooksScopeCurrentHardwareRadioButton))
            {
                UserSettings.WorkbooksScope = MyDevicesScope.CurrentHardware;
            }
            else if (ReferenceEquals(radioButton, this.WorkbooksScopeCurrentBoardRadioButton))
            {
                UserSettings.WorkbooksScope = MyDevicesScope.CurrentBoard;
            }
        }

        // "Sorting of devices" (owner request, 2026-11-07) - the button just checked writes, as for the scope above.
        private void OnDeviceSortingChanged(object? sender, RoutedEventArgs e)
        {
            if (sender is not RadioButton radioButton || radioButton.IsChecked != true)
            {
                return;
            }

            UserSettings.DeviceSorting =
                ReferenceEquals(radioButton, this.DeviceSortingManualRadioButton) ? OwnedDeviceSorting.Manual
                : ReferenceEquals(radioButton, this.DeviceSortingByHardwareBoardNameRadioButton) ? OwnedDeviceSorting.ByHardwareBoardName
                : OwnedDeviceSorting.ByName;
        }

        // ###########################################################################################
        // Fills the currency drop-down from WorklogCurrency.Options and selects the row for the
        // stored code.
        //
        // Built in code rather than as ComboBoxItems in the markup like the Theme drop-down above:
        // there are 68 countries, the list is data that belongs beside the codes it maps to, and
        // hand-written markup rows would be a second copy of that table to keep sorted and in sync.
        //
        // The items are the Option values themselves, with DisplayMemberBinding rendering
        // DisplayName - so the selection handler reads a typed Option back rather than parsing a
        // country and a code out of a formatted string.
        //
        // Selection is set BEFORE the handler is subscribed (in the constructor), matching every
        // other control on this tab: a SelectionChanged raised while restoring the stored value
        // would write that same value straight back.
        // ###########################################################################################
        private void PopulateWorklogCurrencyComboBox()
        {
            this.WorklogCurrencyComboBox.DisplayMemberBinding =
                new Binding(nameof(WorklogCurrency.Option.DisplayName));
            this.WorklogCurrencyComboBox.ItemsSource = WorklogCurrency.Options;
            this.WorklogCurrencyComboBox.SelectedItem = WorklogCurrency.ResolveOption(UserSettings.WorklogCurrencyCode);
        }

        // ###########################################################################################
        // Persists the chosen country's currency CODE - not the country, which is only how the user
        // picks it (see WorklogCurrency). UserSettings raises WorklogCurrencyChanged from the setter,
        // so the Workbooks tab reprints its figures without this tab knowing it exists.
        // ###########################################################################################
        private void OnWorklogCurrencySelectionChanged(object? sender, SelectionChangedEventArgs e)
        {
            if (this.WorklogCurrencyComboBox.SelectedItem is not WorklogCurrency.Option option)
            {
                return;
            }

            UserSettings.WorklogCurrencyCode = option.Code;
        }

        // ###########################################################################################
        // Persists the "Enable experimental demo mode for Minipro" preference when toggled.
        // ###########################################################################################
        private void OnEnableMiniproExperimentalDemoModeChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.EnableMiniproExperimentalDemoMode =
                this.EnableMiniproExperimentalDemoModeCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // The four "Open ... folder" buttons.
        //
        // These are DIFFERENT folders, which is why they are separate buttons rather than the
        // single "data/workbooks/log/settings" one they replaced: that button could only ever open
        // one of them, and named four things while opening the parent of two of them. The
        // oscilloscope images button joined them on 2026-10-13 (owner request).
        //
        // Each resolves the path the app is ACTUALLY using rather than rebuilding the AppData
        // default, because "--data-root=" and "--workbooks-root=" can move the first two elsewhere.
        // Rebuilding the default would open a folder the app is not reading from, which is worse
        // than not offering the button - the user would be looking at stale files while reporting
        // that a change did not take effect.
        //
        // WHICH IS WHY AN UNRESOLVED ROOT IS REPORTED RATHER THAN GUESSED AT. An empty DataRoot or
        // WorkbookRoot means that layer never loaded - and the likeliest reason is a
        // "--workbooks-root=" pointing somewhere currently unreachable, an external drive being the
        // obvious case. Substituting the AppData default there would create an empty folder the app
        // is not using and present it as the user's own, which reads as "my workbooks are gone"
        // rather than as "that drive is not mounted". Naming the problem is the smaller harm.
        // ###########################################################################################
        private async void OnOpenDataFolderClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                if (string.IsNullOrEmpty(DataManager.DataRoot))
                {
                    Logger.Warning("Open data folder: the data root is not resolved, so there is no folder to open");
                    await this.ShowFolderUnavailableDialogAsync("data");
                    return;
                }

                await this.OpenFolderOrExplainAsync(DataManager.DataRoot, "data");
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnOpenDataFolderClick failed - [{ex}]");
            }
        }

        private async void OnOpenWorkbooksFolderClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                if (string.IsNullOrEmpty(WorklogManager.WorkbookRoot))
                {
                    Logger.Warning("Open workbooks folder: the workbook root is not resolved, so there is no folder to open");
                    await this.ShowFolderUnavailableDialogAsync("workbooks");
                    return;
                }

                await this.OpenFolderOrExplainAsync(WorklogManager.WorkbookRoot, "workbooks");
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnOpenWorkbooksFolderClick failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // "Take the introduction tours again" (owner request, 2026-11-11): Main forgets which tours were seen and shows
        // the "Schematics" tab, whose tour starts as it is shown (Main.Tours.cs).
        // ###########################################################################################
        internal event Action? TakeToursAgainRequested;

        private void OnTakeToursAgainClick(object? sender, RoutedEventArgs e) => this.TakeToursAgainRequested?.Invoke();

        // "Errors and warnings" - every one since CRT started (ProblemsWindow; owner request, 2026-11-07).
        private void OnShowProblemsClick(object? sender, RoutedEventArgs e)
        {
            if (TopLevel.GetTopLevel(this) is Window owner)
            {
                ProblemsWindow.ShowFor(owner, this.thisProblemsWatched);
            }
        }

        // The log the button's badges count (Main hands over the run's - WatchProblems).
        private ProblemsLog? thisProblemsWatched;

        // ###########################################################################################
        // THE BUTTON SAYS HOW MANY THE RUN HAS (owner request, 2026-11-09: "show a badge if it has any errors or warnings
        // (danger color for errors and warning color for warning)") - counted again from what the log holds as each one
        // comes, so the badges count exactly what "Errors and warnings" lists. Watched once.
        // ###########################################################################################
        internal void WatchProblems(ProblemsLog log)
        {
            ArgumentNullException.ThrowIfNull(log);

            if (this.thisProblemsWatched is not null)
            {
                return;
            }

            this.thisProblemsWatched = log;
            log.Watch(_ => Dispatcher.UIThread.Post(this.ShowProblemCounts));
            this.ShowProblemCounts();
        }

        private void ShowProblemCounts()
        {
            IReadOnlyList<LoggedProblem> held = this.thisProblemsWatched?.Newest() ?? [];
            int errors = held.Count(problem => problem.IsError);
            int warnings = held.Count - errors;

            this.ProblemsErrorBadge.IsVisible = errors > 0;
            this.ProblemsErrorBadgeText.Text = errors.ToString(System.Globalization.CultureInfo.InvariantCulture);
            this.ProblemsWarningBadge.IsVisible = warnings > 0;
            this.ProblemsWarningBadgeText.Text = warnings.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        // Where oscilloscope captures are saved (owner request, 2026-10-13): the folder chosen in the
        // Oscilloscope tab, else the default "Oscilloscope images" beside the data folder -
        // UserSettings.OscilloscopeImageFolder decides, the one rule the capture itself uses.
        private async void OnOpenOscilloscopeImagesFolderClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole, like the buttons above: an "async void" handler has no caller.
            try
            {
                await this.OpenFolderOrExplainAsync(UserSettings.OscilloscopeImageFolder, "oscilloscope images");
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnOpenOscilloscopeImagesFolderClick failed - [{ex}]");
            }
        }

        // The log, the crash log and the settings file all sit directly in the AppData folder, so
        // this one is the folder itself rather than anything below it.
        private async void OnOpenLogsFolderClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                await this.OpenFolderOrExplainAsync(ResolveAppDataFolder(), "logs and settings");
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnOpenLogsFolderClick failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // The persistent AppData folder that survives Velopack updates - the parent of the default
        // data and workbook folders, and the home of the log, crash log and settings files.
        // ###########################################################################################
        private static string ResolveAppDataFolder()
        {
            var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(appData, AppConfig.AppFolderName);
        }

        // ###########################################################################################
        // Opens one folder, creating it first so a button never fails merely because nothing has
        // been written there yet, and falling back to a dialog naming the path when the platform's
        // file manager cannot be launched. "description" names the folder in the log line only.
        // ###########################################################################################
        private async System.Threading.Tasks.Task OpenFolderOrExplainAsync(string directory, string description)
        {
            try
            {
                Directory.CreateDirectory(directory);

                if (TryOpenDirectory(directory, out string failureDetails))
                {
                    return;
                }

                Logger.Warning(
                    $"Failed to open {description} folder: [{directory}] - launcher details: [{failureDetails}]");

                await this.ShowOpenAppDataFolderFailedDialogAsync(directory);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Failed to open {description} folder: [{directory}] - [{ex.Message}]");
                await this.ShowOpenAppDataFolderFailedDialogAsync(directory);
            }
        }

        // ###########################################################################################
        // Shown when a folder cannot be opened because the app never resolved where it is - an empty
        // DataManager.DataRoot or WorklogManager.WorkbookRoot.
        //
        // Deliberately says nothing about a path: the whole point is that there ISN'T one to name,
        // and printing the AppData default here would send the user to the same wrong folder that
        // opening it would have. The log is where the reason actually is, which is why it is the
        // thing pointed at.
        // ###########################################################################################
        private async System.Threading.Tasks.Task ShowFolderUnavailableDialogAsync(string description)
        {
            await this.ShowFolderDialogAsync(
                "Folder not available",
                $"The {description} folder could not be opened, because the application has not resolved where it is.",
                "This usually means the folder was moved with a command-line parameter and is not reachable right now - " +
                "an external drive that is not connected, for example. The log file records the folder it tried to use.",
                path: null);
        }

        // ###########################################################################################
        // Shows a dialog with the folder's path when the path is known but the platform's file
        // manager could not be launched for it.
        // ###########################################################################################
        private async System.Threading.Tasks.Task ShowOpenAppDataFolderFailedDialogAsync(string directory)
        {
            await this.ShowFolderDialogAsync(
                "Unable to open folder",
                "The application could not open the folder automatically.",
                "You can open it manually using this path:",
                directory);
        }

        // ###########################################################################################
        // The shared body of the two dialogs above: a title, two lines of explanation, and - when
        // there is a path worth showing - a selectable copy of it.
        // ###########################################################################################
        private async System.Threading.Tasks.Task ShowFolderDialogAsync(
            string title,
            string firstLine,
            string secondLine,
            string? path)
        {
            if (TopLevel.GetTopLevel(this) is not Window owner)
            {
                return;
            }

            var closeButton = new Button
            {
                Content = "OK",
                MinWidth = 110,
                HorizontalAlignment = Avalonia.Layout.HorizontalAlignment.Center,
                HorizontalContentAlignment = Avalonia.Layout.HorizontalAlignment.Center
            };

            var dialog = new Window
            {
                Title = title,
                Width = 520,
                MinWidth = 420,
                CanResize = false,
                ShowInTaskbar = false,
                SizeToContent = SizeToContent.Height,
                WindowStartupLocation = WindowStartupLocation.CenterOwner
            };

            // The theme's ground, as every window of CRT's has (2026-11-12): Fluent's was white in the "User preference" theme.
            Handlers.Theming.ThemeResources.Paint(dialog, Window.BackgroundProperty, "Bg");

            closeButton.Click += (_, _) => dialog.Close();

            var body = new StackPanel { Spacing = 14 };

            body.Children.Add(new TextBlock
            {
                Text = firstLine,
                TextWrapping = TextWrapping.Wrap
            });

            body.Children.Add(new TextBlock
            {
                Text = secondLine,
                TextWrapping = TextWrapping.Wrap
            });

            // Only when there is a real path. An empty SelectableTextBlock would render as a blank
            // gap the user reads as something failing to load.
            if (!string.IsNullOrEmpty(path))
            {
                body.Children.Add(new SelectableTextBlock
                {
                    Text = path,
                    TextWrapping = TextWrapping.Wrap
                });
            }

            body.Children.Add(closeButton);

            dialog.Content = new Border
            {
                Padding = new Thickness(18),
                Child = body
            };

            await dialog.ShowDialog(owner);
        }

        // ###########################################################################################
        // Persists the "Open multiple component info windows" preference when the checkbox is toggled.
        // ###########################################################################################
        private void OnMultipleInstancesForComponentPopupChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.MultipleInstancesForComponentPopup =
                this.MultipleInstancesForComponentPopupCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Persists the "Detach thumbnails into their own window" preference and applies it live: moves
        // the Schematics tab's thumbnail gallery into its own window, or restores it into the tab,
        // to match.
        // ###########################################################################################
        private void OnDetachSchematicsThumbnailsChanged(object? sender, RoutedEventArgs e)
        {
            if (this.thisSuppressDetachCheckBoxChanged)
                return;

            bool isDetached = this.DetachSchematicsThumbnailsCheckBox.IsChecked == true;

            this.UpdateRememberThumbnailWindowSettingsPerBoardCheckBoxState();

            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                // Through Main's single entry point, the same one the thumbnail panel's right-click
                // menu and the detached window's own close button use. Its checkbox resync lands
                // back here behind thisSuppressDetachCheckBoxChanged, so it cannot re-enter.
                mainWindow.SetThumbnailsDetached(isDetached);
            }
            else
            {
                UserSettings.DetachSchematicsThumbnails = isDetached;
            }
        }

        // ###########################################################################################
        // Re-reads the "Detach thumbnails into their own window" checkbox from UserSettings without
        // re-entering OnDetachSchematicsThumbnailsChanged - used when the detached window is closed
        // directly (its own OS close button) rather than via this checkbox, so the two stay in sync
        // without looping back into Main.ApplyThumbnailsDetachedState() a second time.
        //
        // The state is PASSED IN by Main (which resolves it once, in
        // ResolveThumbnailsDetachedForCurrentBoard) rather than read from
        // UserSettings.DetachSchematicsThumbnails here: with "Remember thumbnail window settings per
        // board" on it is the PER-BOARD flag that SetThumbnailsDetached writes, so resyncing against
        // the global one made the checkbox visibly re-tick itself to the wrong state after every
        // toggle. Passing it in rather than looking Main up via TopLevel.GetTopLevel also means this
        // works before the tab has been attached to the visual tree - Main holds it as a field and
        // resyncs it whether or not the Configuration tab is the selected one.
        //
        // The parameterless overload keeps the pre-existing behaviour for any caller that has no
        // Main to resolve against (the tab constructed on its own).
        // ###########################################################################################
        internal void RefreshDetachSchematicsThumbnailsCheckBoxFromSettings()
            => this.RefreshDetachSchematicsThumbnailsCheckBoxFromSettings(UserSettings.DetachSchematicsThumbnails);

        internal void RefreshDetachSchematicsThumbnailsCheckBoxFromSettings(bool isDetached)
        {
            this.thisSuppressDetachCheckBoxChanged = true;
            this.DetachSchematicsThumbnailsCheckBox.IsChecked = isDetached;
            this.thisSuppressDetachCheckBoxChanged = false;
            this.UpdateRememberThumbnailWindowSettingsPerBoardCheckBoxState();
        }

        // ###########################################################################################
        // Keeps the "Remember thumbnail window settings per board" checkbox enabled only while
        // "Detach thumbnails into their own window" is ticked - remembering a per-board window layout
        // means nothing while thumbnails are never shown in their own window at all.
        // ###########################################################################################
        private void UpdateRememberThumbnailWindowSettingsPerBoardCheckBoxState()
        {
            this.RememberThumbnailWindowSettingsPerBoardCheckBox.IsEnabled =
                this.DetachSchematicsThumbnailsCheckBox.IsChecked == true;
        }

        // ###########################################################################################
        // Persists the "Remember thumbnail window settings per board" preference. Only reachable
        // while the checkbox is enabled, i.e. while thumbnails are detached - see
        // UpdateRememberThumbnailWindowSettingsPerBoardCheckBoxState.
        // ###########################################################################################
        private void OnRememberThumbnailWindowSettingsPerBoardChanged(object? sender, RoutedEventArgs e)
        {
            UserSettings.RememberThumbnailWindowSettingsPerBoard =
                this.RememberThumbnailWindowSettingsPerBoardCheckBox.IsChecked == true;

            // This toggle switches which TIER "detached or not" is read from (global flag vs. this
            // board's own record), so the answer for the current board can change the moment it is
            // ticked - a board with no per-board record of its own goes from the global "detached"
            // to embedded, and back again when unticked. Re-applying makes the open window and the
            // collapsed thumbnail column follow immediately rather than staying out of line until
            // the next board change or restart, and the resync leaves the detach checkbox showing
            // the tier now in force.
            if (TopLevel.GetTopLevel(this) is Main mainWindow)
            {
                mainWindow.ApplyThumbnailsDetachedStateForPerBoardModeChange();
                mainWindow.RefreshDetachThumbnailsCheckBox();
            }
        }

        // ###########################################################################################
        // Opens a directory with the platform-specific file manager command and returns failure details.
        // ###########################################################################################
        private static bool TryOpenDirectory(string directory, out string failureDetails)
        {
            var attempts = new System.Collections.Generic.List<string>();

            if (OperatingSystem.IsWindows())
            {
                bool success = TryStartShellTarget("explorer.exe", attempts, directory);
                failureDetails = string.Join(" | ", attempts);
                return success;
            }

            if (OperatingSystem.IsMacOS())
            {
                bool success = TryStartCommandWithDiagnostics("open", attempts, directory);
                failureDetails = string.Join(" | ", attempts);
                return success;
            }

            if (OperatingSystem.IsLinux())
            {
                if (TryStartCommandWithDiagnostics("xdg-open", attempts, directory))
                {
                    failureDetails = string.Join(" | ", attempts);
                    return true;
                }

                if (TryStartCommandWithDiagnostics("gio", attempts, "open", directory))
                {
                    failureDetails = string.Join(" | ", attempts);
                    return true;
                }

                failureDetails = string.Join(" | ", attempts);
                return false;
            }

            attempts.Add("Unsupported operating system");
            failureDetails = string.Join(" | ", attempts);
            return false;
        }

        // ###########################################################################################
        // Starts an external command with arguments and records diagnostic details for each attempt.
        // ###########################################################################################
        private static bool TryStartCommandWithDiagnostics(
            string fileName,
            System.Collections.Generic.List<string> attempts,
            params string[] arguments)
        {
            string argumentText = arguments.Length == 0 ? "(none)" : string.Join(" ", arguments);

            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = fileName,
                    UseShellExecute = false,
                    RedirectStandardError = true,
                    RedirectStandardOutput = true
                };

                foreach (var argument in arguments)
                {
                    psi.ArgumentList.Add(argument);
                }

                using var process = Process.Start(psi);

                if (process == null)
                {
                    attempts.Add($"Command [{fileName}] args [{argumentText}] did not start a process");
                    return false;
                }

                if (process.WaitForExit(2000))
                {
                    string standardOutput = process.StandardOutput.ReadToEnd().Trim();
                    string standardError = process.StandardError.ReadToEnd().Trim();

                    if (process.ExitCode == 0)
                    {
                        attempts.Add($"Command [{fileName}] args [{argumentText}] succeeded with exit code [0]");
                        return true;
                    }

                    attempts.Add(
                        $"Command [{fileName}] args [{argumentText}] failed with exit code [{process.ExitCode}] output [{standardOutput}] error [{standardError}]");
                    return false;
                }

                attempts.Add($"Command [{fileName}] args [{argumentText}] started and is still running");
                return true;
            }
            catch (Exception ex)
            {
                attempts.Add($"Command [{fileName}] args [{argumentText}] threw [{ex.GetType().Name}: {ex.Message}]");
                return false;
            }
        }

        // ###########################################################################################
        // Starts a shell target and treats successful process creation as success.
        // This is used for Windows Explorer where exit codes are not reliable for this scenario.
        // ###########################################################################################
        private static bool TryStartShellTarget(
            string fileName,
            System.Collections.Generic.List<string> attempts,
            params string[] arguments)
        {
            string argumentText = arguments.Length == 0 ? "(none)" : string.Join(" ", arguments);

            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = fileName,
                    UseShellExecute = false
                };

                foreach (var argument in arguments)
                {
                    psi.ArgumentList.Add(argument);
                }

                using var process = Process.Start(psi);

                if (process == null)
                {
                    attempts.Add($"Command [{fileName}] args [{argumentText}] did not start a process");
                    return false;
                }

                attempts.Add($"Command [{fileName}] args [{argumentText}] started successfully");
                return true;
            }
            catch (Exception ex)
            {
                attempts.Add($"Command [{fileName}] args [{argumentText}] threw [{ex.GetType().Name}: {ex.Message}]");
                return false;
            }
        }

        // ###########################################################################################
        // Persists whether data should be fetched from the BETA manifest source instead of
        // the production source. Enabling it performs an immediate refresh so the selected source
        // takes effect right away, while disabling it applies on next application launch.
        // ###########################################################################################
        private async void OnDownloadDataFromTestSourceChanged(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole (code review, 2026-10-13): an "async void" handler has no caller,
            // so an exception after an await reached App's handler and ended CRT. Logged, and CRT goes on.
            try
            {
                bool isEnabled = this.DownloadDataFromTestSourceCheckBox.IsChecked == true;
                UserSettings.DownloadDataFromTestSource = isEnabled;

                // The "switch back from BETA" notice is only for someone downloading BETA - it goes the
                // moment they switch back, and comes back if they switch to BETA again undismissed.
                this.thisMainWindow?.RefreshSourceSwitchNotice();

                if (!UserSettings.CheckDataOnLaunch)
                {
                    this.UpdateDownloadDataFromTestSourceCheckBoxState();
                    return;
                }

                if (!isEnabled)
                {
                    return;
                }

                if (TopLevel.GetTopLevel(this) is Main mainWindow)
                {
                    await mainWindow.CheckForDataUpdatesNowAsync();
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnDownloadDataFromTestSourceChanged failed - [{ex}]");
            }
        }





    }
}