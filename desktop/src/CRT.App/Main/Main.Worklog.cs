using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // The worklog bar: which workbook is active per board, the bar's own refresh, workbook
    // activation (from the Workbooks tab or the bar's own picker), the "Add worklog"/"Show
    // worklogs" buttons, and the Workbooks tab's own focus-on-select behaviour. See
    // Main.axaml.cs for the file map of the whole partial class.
    // ###########################################################################################
    public partial class Main
    {
        // ###########################################################################################
        // Resolves the ONE workbook the worklog bar shows, "Show worklogs" draws, and "Add worklog"
        // writes new entries into - the single notion of "the active workbook" every worklog-facing
        // control in Main and TabSchematics shares.
        //
        // Defaults to the board's newest workbook (open or closed - see RefreshWorklogBar's header
        // for why status is not a filter here). Selecting a workbook on the Workbooks tab
        // (TabWorkbooks.SelectWorkbook, via ActivateWorkbook below) overrides that default by saving
        // the choice in UserSettings.ActiveWorkbookIdByBoard, so "activating" an older or closed
        // workbook makes IT the one every other worklog surface acts on until something reactivates
        // the newest one again.
        //
        // The saved id is validated against this board's actual workbooks on every call rather than
        // trusted blindly: a workbook can be deleted from disk by hand, or the saved id can be stale
        // after switching boards, and an unvalidated id would otherwise make the bar quietly show
        // nothing (or another board's workbook, if ids ever collided) instead of falling back.
        //
        // The rule itself lives in WorklogManager.ResolveActiveWorkbook, not here: the Workbooks tab
        // needs the same answer for its highlighted card, and two copies of "saved id if valid, else
        // newest" is exactly how the card and the bar came to disagree. This wrapper only fetches
        // the two inputs.
        // ###########################################################################################
        // internal rather than private so the component popup's "attach capture to worklog" flow can
        // ask the same question this window does, rather than re-deriving "which workbook" a third
        // time - WorklogManager.ResolveActiveWorkbook's own header is explicit that it is the ONE
        // place that rule lives.
        //
        // AMONG THE DEVICE PICKED'S WORKBOOKS while one is (owner decision, 2026-11-06: "Only the device's";
        // OwnedDeviceRepairs.WorkedIn) - none of them on the board, none active. The pick is the one
        // RefreshWorklogBar has checked and saved (OwnedDeviceRepairs.BarFilter); with the worklog off
        // nothing is narrowed, as nothing there is read.
        internal static WorkbookRecord? ResolveActiveWorkbookForBoard(string boardKey) =>
            WorklogManager.ResolveActiveWorkbook(
                OwnedDeviceRepairs.WorkedIn(
                    WorklogManager.GetWorkbooksForBoard(boardKey),
                    UserSettings.EnableWorklog ? UserSettings.WorklogBarDeviceId : null),
                UserSettings.GetActiveWorkbookId(boardKey));

        // ###########################################################################################
        // Activates a workbook for its board: persists it as the board's active workbook (so it
        // survives a tab switch, a board switch and back, and an app restart) and refreshes every
        // worklog surface that depends on "the active workbook" - the bar, and (via
        // TabSchematicsControl.SetShowWorklogEntriesList inside RefreshWorklogBar) the Schematics
        // tab's "Show worklogs" overlay for whichever schematic is on screen there.
        //
        // Called from TabWorkbooks.SelectWorkbook when the user clicks a card in the Workbooks tab -
        // see that method for why the caller ALSO switches to the Schematics tab, which this method
        // deliberately does not do itself (a board/data refresh must be able to call this without
        // stealing the user's current tab).
        // ###########################################################################################
        // ###########################################################################################
        // Sets the component highlight-rect cache and tells everything that reads it.
        //
        // The cache physically lives on TabSchematics (it is built as a side effect of that tab's
        // board load and most of its readers are there), but MAIN is what actually owns it: all four
        // writes are here - a board switch blanking it, the board load populating it, and both
        // region-filter paths rebuilding it - and TabSchematics never assigns it at all.
        //
        // Routing every write through this one method exists for the SECOND reader. The Workbooks
        // tab needs the same cache for a pill's "Mark components in scope" checklist, and the pane's
        // pills go on screen before the board load's fire-and-forget task has populated it: click one
        // in that window and the lookup missed, the checklist was silently skipped, and the two
        // modals were no longer identical - the exact bug this feature was written to fix, back as an
        // intermittent one. A region switch had the same gap from the other end, leaving the pane
        // stale against a cache that had just been rebuilt with a different region's rects.
        //
        // Refreshing the board pane from here rather than from each write site means a fifth write
        // added later cannot forget to.
        // ###########################################################################################
        private void SetComponentHighlightRects(Dictionary<string, Dictionary<string, List<Rect>>> highlightRects)
        {
            this.TabSchematicsControl.highlightRectsBySchematicAndLabel = highlightRects;

            // Snapshotted from the same _currentBoardDraftSummary the component list chip reads
            // (session 2b) - see that field's own header comment. Set alongside the rects it
            // describes for the same reason: every write to highlightRectsBySchematicAndLabel goes
            // through this one method, so a fifth write added later cannot forget to keep the two
            // in sync either.
            this.TabSchematicsControl.draftedHighlightKeys = this._currentBoardDraftSummary.DraftedHighlightKeys is HashSet<string> set
                ? set
                : new HashSet<string>(this._currentBoardDraftSummary.DraftedHighlightKeys, StringComparer.OrdinalIgnoreCase);

            // Only while the tab is shown - attaching builds it again (TabWorkbooks.RefreshWorkbooksIfShown, 2026-11-16).
            this.TabWorkbooks?.RefreshBoardPreviewsIfShown();
        }

        public void ActivateWorkbook(string boardKey, int workbookId)
        {
            if (string.IsNullOrWhiteSpace(boardKey))
                return;

            // An entry-drawing mode started for the PREVIOUSLY active workbook captured that
            // workbook's id (BeginWorklogEntryMode), and nothing about switching tabs cancels it. So
            // without this, activating another workbook here left the cross cursor live on the
            // Schematics tab and the next drawn entry was written into the workbook the user had just
            // navigated away from, while every visible surface named the new one.
            // ApplyWorklogBarVisibility already performs the same teardown when the feature is
            // switched off; this is the other way "which workbook is being written to" can change.
            this.TabSchematicsControl.CancelWorklogEntryMode();

            this.FollowWorkbookInDevicePick(workbookId);
            UserSettings.SetActiveWorkbookId(boardKey, workbookId);
            this.RefreshWorklogBar();
        }

        // ###########################################################################################
        // A workbook activated that is not on the device picked takes the pick along - its own device, or
        // all devices for one on none (OwnedDeviceRepairs.PickFollowing): CRT works only in the device
        // picked's workbooks, so the workbook activated would otherwise be one nothing shows. A workbook
        // made just now, or on a device added just now in "Add workbook", is read from disk.
        // ###########################################################################################
        private void FollowWorkbookInDevicePick(int workbookId)
        {
            if (UserSettings.WorklogBarDeviceId is not { } picked)
            {
                return;
            }

            WorkbookRecord? workbook = this.thisWorkbooksLastRead.FirstOrDefault(each => each.Id == workbookId)
                ?? WorklogManager.GetAllWorkbooks().FirstOrDefault(each => each.Id == workbookId);

            List<OwnedDeviceRecord> devices = workbook?.OwnedDeviceId is { } deviceId && this.thisDevicesLastRead.All(device => device.Id != deviceId)
                ? OwnedDeviceStore.GetAll()
                : this.thisDevicesLastRead;

            UserSettings.WorklogBarDeviceId = OwnedDeviceRepairs.PickFollowing(picked, workbook, devices);
        }

        // ###########################################################################################
        // Lets the worklog bar's own workbook picker activate any workbook it lists directly - including
        // one for a board other than the one currently on screen, since the picker lists the device's
        // workbooks on every board (Main.FillBarPickers). Guarded by _suppressWorklogJobBoxSave so
        // RefreshWorklogBar re-seeding the box's ItemsSource/SelectedItem does not loop back in here.
        // ###########################################################################################
        private void OnWorklogJobBoxSelectionChanged(object? sender, SelectionChangedEventArgs e)
        {
            if (this._suppressWorklogJobBoxSave)
                return;

            if (this.WorklogJobBox.SelectedItem is not WorkbookRecord selected)
                return;

            this.ActivateWorkbookAcrossBoards(selected.BoardKey, selected.Id);
        }

        // ###########################################################################################
        // Activates a workbook that may belong to a board other than the one currently on screen -
        // shared by the worklog bar's own picker (OnWorklogJobBoxSelectionChanged) and the Workbooks
        // tab's "Show all workbooks" scope (TabWorkbooks.SelectWorkbook), both of which can now list
        // workbooks for every board rather than just the current one.
        //
        // Same-board case: identical to clicking a card when the tab is scoped to the current board -
        // just calls ActivateWorkbook.
        //
        // Different-board case: the hardware/board selectors are switched FIRST. Persisting the
        // target workbook as its board's active one before that switch (rather than after, via
        // ActivateWorkbook) matters because switching BoardComboBox.SelectedItem starts the async
        // OnBoardSelectionChanged, and that method calls RefreshWorklogBar itself once the board
        // finishes loading (see its own comment on why that call moved after _currentBoardData is
        // assigned) - so by the time it does, ResolveActiveWorkbookForBoard must already see this
        // choice as the saved one, or the freshly loaded board would show its OWN newest workbook
        // instead of the one just picked. Calling ActivateWorkbook here too, after triggering the
        // switch, would be redundant at best and would run against the board being LEFT rather than
        // the one being entered.
        // ###########################################################################################
        public void ActivateWorkbookAcrossBoards(string boardKey, int workbookId)
        {
            if (string.IsNullOrWhiteSpace(boardKey))
                return;

            if (string.Equals(boardKey, this.GetCurrentBoardKey(), StringComparison.Ordinal))
            {
                this.ActivateWorkbook(boardKey, workbookId);
                return;
            }

            // Before anything of it is remembered: a picture tool on keeps its board (RefusesAnotherBoardForTool).
            if (this.RefusesAnotherBoardForTool(boardKey))
            {
                return;
            }

            if (!TryResolveHardwareAndBoardForBoardKey(boardKey, out _, out _))
            {
                // The board this workbook belongs to is no longer in the synced data (its Excel entry
                // was removed by a later sync), so there is nothing to switch to. Refresh instead of
                // switching, so every surface goes back to naming the workbook that IS active rather
                // than one that cannot be reached.
                this.RefreshWorklogBar();
                return;
            }

            this.FollowWorkbookInDevicePick(workbookId);
            UserSettings.SetActiveWorkbookId(boardKey, workbookId);

            this.TabSchematicsControl.CancelWorklogEntryMode();

            this.SwitchToBoard(boardKey);
        }

        // ###########################################################################################
        // The board `boardKey` names selected in the drop-downs at the top - its load draws everything
        // again. False when CRT does not list it. Shared by a workbook activated on another board and a
        // device picked whose own board is not the one shown (Main.Devices.cs).
        // ###########################################################################################
        private bool SwitchToBoard(string boardKey)
        {
            if (!TryResolveHardwareAndBoardForBoardKey(boardKey, out string hardwareName, out string boardName))
            {
                return false;
            }

            // Switching HardwareComboBox first (if needed) synchronously repopulates BoardComboBox's
            // ItemsSource via OnHardwareSelectionChanged before BoardComboBox.SelectedItem is set -
            // setting the board first would pick an index into the OLD hardware's board list.
            //
            // _pendingBoardSelectionOverride makes that hardware switch land directly on the board we
            // are actually after. Without it OnHardwareSelectionChanged selects the new hardware's
            // SAVED last board, running a whole board load for a board nobody asked for before the
            // real one is set - see the field's own comment.
            var currentHardware = this.HardwareComboBox.SelectedItem as string;
            if (!string.Equals(currentHardware, hardwareName, StringComparison.OrdinalIgnoreCase))
            {
                this._pendingBoardSelectionOverride = boardName;
                this.HardwareComboBox.SelectedItem = hardwareName;

                // Cleared by OnHardwareSelectionChanged, which also selected boardName for us - so
                // the assignment below is a no-op in the normal case and only does real work if that
                // handler could not honour the override (the board vanished between the lookup above
                // and the switch).
            }

            this.BoardComboBox.SelectedItem = boardName;
            return true;
        }

        // ###########################################################################################
        // Switches the main tab strip to Schematics, if it is not already there. A public wrapper
        // rather than exposing MainTabControl/SchematicsTabItem themselves to other tabs: those
        // fields are Avalonia's own x:Name-generated ones, and TabWorkbooks (the one other caller
        // that needs this, from SelectWorkbook) has no business reaching into Main's tab control
        // directly - the same reasoning OnWorklogAddEntryClick already followed for itself.
        // ###########################################################################################
        public void SwitchToSchematicsTab()
        {
            // Null-guarded like ApplyOscilloscopeTabVisibility and ApplyWorklogBarVisibility, its two
            // siblings that reach for the same control. This is public and callable from another tab
            // now, so it can no longer assume it only runs at a point where the tab control is up.
            if (this.MainTabControl == null || this.SchematicsTabItem == null)
                return;

            if (!ReferenceEquals(this.MainTabControl.SelectedItem, this.SchematicsTabItem))
                this.MainTabControl.SelectedItem = this.SchematicsTabItem;
        }

        // ###########################################################################################
        // Gives the Workbooks tab's own search box priority focus the moment it becomes the selected
        // tab - see TabWorkbooks.FocusSearchBox for how that coexists with the global "steal focus
        // into ComponentSearchTextBox" handler wired in the constructor (which now excludes this tab
        // by header). The Drafts tab gets the same treatment while its table editor is open
        // (2026-09-24). Every OTHER tab is left alone: this handler only ever hands focus TO those
        // two, never takes it away when leaving - the global handler's own per-click logic
        // already covers every tab that wants ComponentSearchTextBox back, including this one once
        // the user clicks something on it.
        //
        // e.Source MUST be checked against MainTabControl itself. SelectionChanged is a bubbling
        // routed event, and several tabs hold their own ListBox/ComboBox controls (the Schematics
        // tab's thumbnail list among them) - without this guard, selecting a thumbnail or any other
        // nested list would bubble up through MainTabControl and re-fire this, stealing focus back
        // to the search box away from whatever the user had just clicked on the Workbooks tab.
        // ###########################################################################################
        private void OnMainTabControlSelectionChanged(object? sender, SelectionChangedEventArgs e)
        {
            if (!ReferenceEquals(e.Source, this.MainTabControl))
            {
                return;
            }

            // The sidebar and the worklog bar collapse while the Maintainer tab is selected, and
            // come back on leaving it (Main.Maintainer.cs).
            this.ApplyMaintainerLayoutForSelection(e);

            // The Contribute tab has lists of its own on the far left, in place of the other tabs' (Main.ContributeLists.cs),
            // and the "Workbooks" tab its "My devices" there (Main.DeviceList.cs).
            this.FollowContributeTabInLists();
            this.FollowWorkbooksTabInLeftPanel();

            // "Draw trace" is the Schematics tab's: leaving the tab stops it (code review, 2026-10-29 -
            // left on, the window's Escape went on taking a key meant for another tab).
            if (!ReferenceEquals(this.MainTabControl?.SelectedItem, this.SchematicsTabItem))
            {
                this.TabSchematicsControl.SetDrawingTraces(false);

                // A SHIFT held is let go of as the tab is left: let go of elsewhere, the tab never heard it, and its pins
                // stayed numbered (code review, 2026-11-18). Pressed again on the tab, it is heard again.
                this.LetGoOfShiftForSchematics();
            }

            if (ReferenceEquals(this.MainTabControl?.SelectedItem, this.WorkbooksTabItem))
            {
                this.TabWorkbooks?.FocusSearchBox();
            }

            // The Contribute tab's table editor owns the keyboard while it is open - see
            // ShouldReturnFocusToComponentSearch. Coming back to the tab puts focus back in it.
            if (ReferenceEquals(this.MainTabControl?.SelectedItem, this.ContributeTabItem))
            {
                this.TabDrafts.FocusTableIfOpen();

                // Back where "Show on board" was asked for - the way back is no longer offered.
                this.TakeBackToContributeAway();
            }

            // The tab's introduction tour, the first time it is shown - and one showing for another tab put away
            // (Main.Tours.cs).
            this.PutTourAwayForAnotherTab();
            this.OfferTourSoon(Main.TourAfterTabShown);
        }

        // ###########################################################################################
        // Refreshes the worklog bar's content for the currently selected board: that board's active
        // workbook (see ResolveActiveWorkbookForBoard), the device it is on, or neither.
        //
        // The bar deliberately shows the active workbook whether it is Open or Closed. Resolving a
        // workbook's last outstanding entry closes it automatically, and showing only open workbooks
        // meant a finished workbook disappeared from the UI entirely - indistinguishable from having
        // been deleted. Status is presentation only: it picks the status dot's color and appears in
        // the label, and changes nothing about what the bar's buttons offer. "Add worklog" still works
        // on a closed workbook (adding a still-Open entry reopens it through the normal
        // RecomputeWorkbookStatus rule), as does the "Show worklogs" toggle.
        // ###########################################################################################
        public void RefreshWorklogBar()
        {
            if (this.WorklogJobBox == null)
                return;

            string boardKey = this.GetCurrentBoardKey();

            // ONE disk scan for both lists. GetAllWorkbooks and GetWorkbooksForBoard each go through
            // ReadAllWorkbooks, which enumerates every workbook folder and does File.Exists +
            // ReadAllText + Deserialize per folder, uncached - so calling both would scan the whole
            // Workbook tree twice on every board change, entry save, workbook create/close/delete and
            // card click. The board-scoped list is a SUBSET of the full one, so it is filtered here
            // rather than re-read; the ordering (descending id, newest first) is GetAllWorkbooks' own
            // and is exactly what GetWorkbooksForBoard would have produced.
            var allWorkbooks = WorklogManager.GetAllWorkbooks();
            var workbooks = allWorkbooks
                .Where(w => string.Equals(w.BoardKey, boardKey, StringComparison.Ordinal))
                .ToList();

            // The user's devices, read ONCE too - for the device picker, the bar naming a repair's
            // device and the Workbooks tab's "My devices". Not read at all with the worklog off.
            List<OwnedDeviceRecord> devices = UserSettings.EnableWorklog ? OwnedDeviceStore.GetAll() : [];

            // Kept for a device pick (Main.Devices.cs) - nothing is read a second time for it.
            this.thisWorkbooksLastRead = allWorkbooks;
            this.thisDevicesLastRead = devices;

            // THE DEVICE PICKED - the bar's "Device" drop-down and "My devices"' mark, one choice - checked
            // FIRST and saved (OwnedDeviceRepairs.BarFilter: a device gone, or another board shown with none
            // of its workbooks, is all devices again), as the active workbook is resolved among its
            // workbooks only (owner decision, 2026-11-06: "Only the device's") and the tab reads it. With
            // the worklog off nothing was read, and what was picked is kept for when it comes back.
            OwnedDeviceRecord? picked = UserSettings.EnableWorklog
                ? OwnedDeviceRepairs.BarFilter(UserSettings.WorklogBarDeviceId, devices, boardKey, allWorkbooks, this.CanShowBoard)
                : null;

            if (picked is null && UserSettings.EnableWorklog)
            {
                UserSettings.WorklogBarDeviceId = null;
            }

            List<WorkbookRecord> workedIn = OwnedDeviceRepairs.WorkedIn(workbooks, picked?.Id);
            var activeWorkbook = WorklogManager.ResolveActiveWorkbook(workedIn, UserSettings.GetActiveWorkbookId(boardKey));
            bool hasWorkbook = activeWorkbook != null;

            // Workbooks there to work in, none chosen - "Clear" under the workbook list (Main.ClearWorkbookPick).
            bool noneChosen = !hasWorkbook && workedIn.Count > 0;

            // The Workbooks tab's list is rebuilt from here rather than from its own wiring: this
            // method is already the single place worklog state is refreshed from - board changes,
            // entry saves, workbook creation and closure all reach it - so the tab cannot go stale
            // in a case the bar handles and the tab forgot about.
            //
            // Skipped entirely when the worklog feature is switched off. That rebuild decodes every
            // schematic image with an entry in the active workbook (full-resolution PNGs, hundreds of
            // MB of BGRA on a big board) and re-reads entries.json, and it ran on every board change
            // for a user who has the whole feature disabled and the tab hidden. Safe to skip because
            // ApplyWorklogBarVisibility rebuilds the tab on the enable side before revealing it, so
            // it cannot come back showing what was last rendered.
            //
            // And only while the tab is SHOWN (2026-11-16, performance walkthrough: hidden, it was rebuilt
            // at every board switch for nobody): attaching builds it again from disk, and a card clicked
            // in it - ActivateWorkbook -> RefreshWorklogBar - finds it shown (TabWorkbooks.RefreshWorkbooksIfShown).
            if (UserSettings.EnableWorklog)
            {
                // The tab's own list shows the device picked's workbooks, on any board, as the bar's
                // "Workbook" drop-down does (owner request, 2026-11-06: "it will only show the workbooks for
                // this device"); with none picked, those the Configuration tab's scope lists - every
                // board's, the hardware's, or this board's (MyDevicesScope) - all from the one read
                // above; board is still used to resolve which workbook is active and to filter the
                // fallback when no explicit choice was made (see TabWorkbooks.RefreshWorkbooks).
                string scope = UserSettings.WorkbooksScope;
                List<WorkbookRecord> listed = picked is { } device
                    ? OwnedDeviceRepairs.Of(device.Id, allWorkbooks)
                    : scope switch
                    {
                        MyDevicesScope.CurrentBoard => workbooks,
                        _ => allWorkbooks.Where(workbook => MyDevicesScope.Holds(scope, workbook.BoardKey, boardKey)).ToList(),
                    };

                // Every workbook too, for a device's page, and the devices - read here already, never
                // a second time there (code review, 2026-10-28).
                this.TabWorkbooks?.RefreshWorkbooksIfShown(listed, allWorkbooks, devices);
            }

            // These follow the ACTIVE workbook: there are no entries to draw and nothing to add an entry
            // to when this board has no workbook.
            this.WorklogShowEntriesPanel.IsVisible = hasWorkbook;
            this.WorklogAddEntryButton.IsVisible = hasWorkbook;

            if (!hasWorkbook || activeWorkbook!.Id != this._worklogShowEntriesWorkbookId)
            {
                // A different (or no) workbook is now shown - re-seed the checkbox from the user's
                // saved preference and apply it to this workbook directly, rather than relying on
                // IsCheckedChanged (which will not fire below when the new value matches what the
                // checkbox already showed for the previous workbook).
                //
                // The write is suppressed because it is this code seeding the checkbox, not the
                // user clicking it: showByDefault is forced false whenever the board has no
                // workbook, and letting that reach the handler would persist it as the user's
                // preference. See _suppressWorklogShowEntriesSave.
                bool showByDefault = hasWorkbook && UserSettings.WorklogShowEntriesChecked;

                this._suppressWorklogShowEntriesSave = true;
                try
                {
                    this.WorklogShowEntriesCheckBox.IsChecked = showByDefault;
                }
                finally
                {
                    this._suppressWorklogShowEntriesSave = false;
                }

                int workbookId = showByDefault ? activeWorkbook!.Id : 0;
                this._worklogShowEntriesWorkbookId = workbookId;
                this.TabSchematicsControl.SetShowWorklogEntriesList(showByDefault, workbookId);
            }
            else
            {
                // Same workbook as before, but its ENTRIES may have just changed - an area redrawn,
                // "Show marked area" ticked, an entry added or deleted. The branch above only fires
                // when the shown WORKBOOK changes, so without this the schematic overlay and the
                // thumbnail pills kept drawing the entry as it was before the edit until something
                // else happened to rebuild them. Reported as the marker not updating.
                this.TabSchematicsControl.RefreshWorklogEntriesListForCurrentWorkbook();
            }

            // The bar's two drop-downs: the device the active workbook is on, and that device's workbooks -
            // its status at the end of each line, the counts and dates of the workbook that stood beside it
            // until 2026-11-06 gone (owner request: "too much info there now"). Main.Devices.cs.
            this.FillBarPickers(devices, allWorkbooks, activeWorkbook, picked, noneChosen);
        }

        // ###########################################################################################
        // "Add workbook" ("Create new workbook" until 2026-11-06): opens the form for the currently
        // selected board and ACTIVATES the workbook it creates.
        //
        // ActivateWorkbook, not a bare RefreshWorklogBar: "which workbook is active" used to be
        // "the board's newest", which a just-created workbook always was, so a plain refresh was
        // enough. It is now ResolveActiveWorkbookForBoard, which prefers a previously-saved
        // ActiveWorkbookIdByBoard entry whenever that id still names a real workbook - so after the
        // user has ever clicked a card in the Workbooks tab, a refresh alone would leave the bar,
        // "Show worklogs" and "Add worklog" pointing at the OLD workbook and write the next drawn
        // entry into it rather than into the one just created and named.
        // ###########################################################################################
        private async void OnWorklogCreateWorkbookClick(object? sender, RoutedEventArgs e)
        {
            // "async void" - see OnBoardSelectionChanged. The prologue here is not exception-free
            // either: Initialize loads XAML, and ShowDialog can throw synchronously.
            try
            {
                string boardKey = this.GetCurrentBoardKey();
                if (string.IsNullOrWhiteSpace(boardKey))
                    return;

                // The one place the form is opened (Main.Devices.cs) - a device added in it is shown
                // whatever it closes with.
                var record = await this.ShowCreateWorkbookAsync(this, boardKey, this.DeviceForNewWorkbook(boardKey));
                if (record == null)
                    return;

                this.ActivateWorkbook(boardKey, record.Id);
            }
            catch (Exception ex)
            {
                Logger.Critical($"Creating a workbook failed: [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // "Add device" on the bar (owner request, 2026-11-06: with no device and no workbook "all you see in
        // that top-bar is 'Create new workbook' - you do not have an option to create a new device"): the
        // "Workbooks" tab's own "Add device" - the form on any hardware and board, no workbook made, shown
        // over CRT's window whichever tab is shown - and, once one is added, that tab shown on the device's
        // page, where "New repair" starts its first.
        // ###########################################################################################
        private async void OnWorklogAddDeviceClick(object? sender, RoutedEventArgs e)
        {
            // Nothing may leave an async void handler: App lets such an exception end CRT.
            try
            {
                await this.AddDeviceFromBarAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"Adding a device from the worklog bar failed - [{ex}]");
            }
        }

        internal async Task AddDeviceFromBarAsync()
        {
            if (await this.TabWorkbooks.AddDeviceAsync() && this.WorkbooksTabItem.IsVisible)
            {
                this.MainTabControl.SelectedItem = this.WorkbooksTabItem;
            }
        }

        // ###########################################################################################
        // Switches to the Schematics tab and enters worklog entry-drawing mode for the ACTIVE
        // workbook - the one ResolveActiveWorkbookForBoard resolves, which the bar is already
        // showing. Not the Open-only lookup, so this keeps working on a closed workbook - the entry
        // it adds is Open, which reopens the workbook anyway.
        // ###########################################################################################
        private void OnWorklogAddEntryClick(object? sender, RoutedEventArgs e)
        {
            var activeWorkbook = ResolveActiveWorkbookForBoard(this.GetCurrentBoardKey());
            if (activeWorkbook == null)
                return;

            this.SwitchToSchematicsTab();

            if (!this.TabSchematicsControl.BeginWorklogEntryMode(activeWorkbook.Id))
                return;

            this.WorklogAddEntryButton.IsEnabled = false;
            this.WorklogCancelEntryButton.IsVisible = true;
        }

        // ###########################################################################################
        // Cancels the in-progress worklog entry-drawing mode. TabSchematics calls back into
        // ResetWorklogEntryModeButtons() once it has actually torn the mode down, so the buttons
        // stay in sync whether cancellation came from here, Escape, or the entry editor closing.
        // ###########################################################################################
        private void OnWorklogCancelEntryClick(object? sender, RoutedEventArgs e)
        {
            this.TabSchematicsControl.CancelWorklogEntryMode();
        }

        // ###########################################################################################
        // Toggles the "Show worklogs" list view for the workbook the bar is showing, and saves the
        // checked state as the user's default for next time. TabSchematics scopes what it actually
        // draws to the schematic currently on screen - see TabSchematics.Worklog.cs's
        // RefreshWorklogEntriesListOverlay for why. Uses the same latest-workbook lookup the bar
        // does, so a closed workbook's entries stay viewable.
        //
        // Only a real user toggle is saved: RefreshWorklogBar seeds the checkbox programmatically
        // and suppresses the save, because the value it seeds is derived from the board on screen
        // rather than from the user's intent. It applies the overlay itself, so returning early
        // here loses nothing.
        // ###########################################################################################
        private void OnWorklogShowEntriesCheckedChanged(object? sender, RoutedEventArgs e)
        {
            if (this._suppressWorklogShowEntriesSave)
                return;

            bool isChecked = this.WorklogShowEntriesCheckBox.IsChecked == true;
            UserSettings.WorklogShowEntriesChecked = isChecked;

            var activeWorkbook = ResolveActiveWorkbookForBoard(this.GetCurrentBoardKey());
            int workbookId = isChecked && activeWorkbook != null ? activeWorkbook.Id : 0;

            this._worklogShowEntriesWorkbookId = workbookId;
            this.TabSchematicsControl.SetShowWorklogEntriesList(isChecked && activeWorkbook != null, workbookId);
        }

        // ###########################################################################################
        // Makes the "Show worklogs" text act like part of the checkbox it labels, since a bare
        // TextBlock does not react to clicks on its own. Toggling the checkbox itself fires
        // IsCheckedChanged, which does the actual work and persists the preference.
        // ###########################################################################################
        private void OnWorklogShowEntriesLabelPointerPressed(object? sender, PointerPressedEventArgs e)
        {
            this.WorklogShowEntriesCheckBox.IsChecked = !(this.WorklogShowEntriesCheckBox.IsChecked == true);
        }

        // ###########################################################################################
        // Restores the worklog bar's "Add worklog" / "Cancel" buttons to their idle state.
        // Called by TabSchematics whenever worklog entry-drawing mode ends, regardless of trigger.
        // ###########################################################################################
        public void ResetWorklogEntryModeButtons()
        {
            this.WorklogAddEntryButton.IsEnabled = true;
            this.WorklogCancelEntryButton.IsVisible = false;
        }
    }
}
