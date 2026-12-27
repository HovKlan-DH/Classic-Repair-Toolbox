using Handlers.DataHandling;
using Handlers.Online;
using System;
using System.IO;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "Add a new board" (NewContributeStrategy.md Phase 2, session 2c, task 9) - opens
    // NewBoardWindow, creates the local draft the answer describes, and navigates to it. See
    // Main.axaml.cs for the file map of the whole partial class.
    //
    // This replaces a manual procedure documented in Assets/Wiki/Add-new-board-with-KiCad-data.md:
    // copying an existing board folder by hand, emptying a copied .xlsx while keeping every sheet
    // name exact, and creating a version-named "_UserContribution" workbook to register the board
    // in. Every one of those steps was a place to get it silently wrong.
    //
    // NOTHING HERE WRITES AN .xlsx, and that is the design rather than an omission. The board
    // "workbook" for a drafted board is its draft.json, whose sections ARE BoardData's schema
    // (see DraftDataStore's DraftJsonRoot). Writing an empty Excel file under Drafts/ would be the
    // same second-mechanism mistake the label editor's redirect already rejected.
    //
    // The navigation at the end deliberately drives the ORDINARY board-selection path - the same
    // combo box assignments any other board switch makes - so "from that point everything is
    // ordinary CRT" is true structurally rather than by discipline. There is no second flow for a
    // drafted board to drift away from.
    // ###########################################################################################
    public partial class Main
    {
        // ###########################################################################################
        // Asks for the new board's identity, creates its draft, and selects it. Does nothing at all
        // when the dialog is cancelled.
        // ###########################################################################################
        internal async Task OpenNewBoardWindowAsync()
        {
            // *** NOT WHILE A PICTURE TOOL IS ON (code review, 2026-12-07). *** The board made is shown by refreshing the drop-downs,
            // which reads the board on screen again and ended "Mark components" or "Align KiCad" - their work not yet saved went
            // without a word, and the new board's selection, no longer refused, followed. The tool is shown instead, as
            // "Edit component" does (EditComponentAsync).
            if (this.IsPictureToolOn)
            {
                this.SwitchToSchematicsTab();
                return;
            }

            // The next step is in the Contribute tab, which says "CRT has to be updated" - out of
            // reach under its cover. Nothing is asked or made (code review, 2026-10-09). The first
            // draft of a run asks the server first, so this can fire (code review, 2026-10-10;
            // Main.UpdateRequired.cs).
            await this.AskApiRevisionBeforeFirstDraftAsync();

            if (this.TabDrafts.IsUpdateRequiredShown)
            {
                this.TabDrafts.ShowDraftProblem(AppUpdateRequiredWording.NoDraftWhileDraftsTabCovered);
                return;
            }

            this.TabDrafts.ShowDraftProblem(null);

            var window = new NewBoardWindow();
            window.Initialize(DataManager.HardwareBoards);

            var registration = await window.ShowDialog<NewBoardRegistration?>(this);
            if (registration == null)
            {
                return;
            }

            if (!this.TryCreateNewBoard(registration))
            {
                return;
            }

            // The new board exists on disk but nothing in memory knows about it yet. This is the
            // narrow re-scan rather than a full main-workbook reload - see its own comment.
            DataManager.RefreshDraftOnlyBoards();

            this.RefreshHardwareAndBoardSelectionsAfterMainExcelSync();
            this.ApplyContributeTabState();
            this.SelectBoard(registration.HardwareName, registration.BoardName);

            // ###########################################################################################
            // *** AND LAND ON THE CONTRIBUTE TAB, because that is where the next step is (owner
            // request, 2026-09-24, for the Drafts tab). ***
            //
            // Creating a board is never the end of a task: the contributor now has to add pictures,
            // KiCad data and components, and every one of those actions lives on the Contribute tab.
            //
            // AFTER SelectBoard, not before: that call drives the ordinary board-selection path, and
            // the tab shows the board it loads.
            // ###########################################################################################
            this.SwitchToContributeTab();
        }

        // ###########################################################################################
        // A new board's name changed on the Contribute tab (TabDrafts.BoardName.cs; 2026-11-01), its
        // draft moved already: what this machine keeps under the old name carried over - its settings,
        // traces, worklogs and devices (BoardKeyMove) - and the board shown under the new one, by the
        // same steps a board just created takes. Notes alone come the same way, the board read again.
        // ###########################################################################################
        internal void AfterBoardRenamed(HardwareBoardEntry entry, NewBoardRegistration renamed)
        {
            string from = CatalogueVisibility.BuildKey(entry.HardwareName, entry.BoardName);
            string to = CatalogueVisibility.BuildKey(renamed.HardwareName, renamed.BoardName);

            BoardKeyMove.Run(from, to);
            this.CarryListsToRenamedBoard(from, to);

            // Its oscilloscope collections name the board too - left, they were no longer the board's (code review, 2026-11-27:
            // the pick moved with the settings, and the popup found none of them under the new name).
            this.Collections.RenameBoard(entry.HardwareName, entry.BoardName, renamed.HardwareName, renamed.BoardName);

            DataManager.RefreshDraftOnlyBoards();

            this.RefreshHardwareAndBoardSelectionsAfterMainExcelSync();
            this.ApplyContributeTabState();
            this.SelectBoard(renamed.HardwareName, renamed.BoardName);
        }

        // ###########################################################################################
        // Moves to the Contribute tab. The twin of SwitchToSchematicsTab, and null-guarded for the
        // same reason: it is callable from another tab, so it cannot assume the tab control is up.
        // ###########################################################################################
        internal void SwitchToContributeTab()
        {
            if (this.MainTabControl == null || this.ContributeTabItem == null)
            {
                return;
            }

            if (!ReferenceEquals(this.MainTabControl.SelectedItem, this.ContributeTabItem))
            {
                this.MainTabControl.SelectedItem = this.ContributeTabItem;
            }
        }

        // ###########################################################################################
        // Rebuilds the hardware/board drop-downs after a draft-only board appeared or disappeared,
        // preserving the current selection where it still exists. A named wrapper rather than
        // widening RefreshHardwareAndBoardSelectionsAfterMainExcelSync's own visibility: the two
        // callers have nothing to do with a main-Excel sync, and the method name is the only place
        // that reason is recorded.
        // ###########################################################################################
        internal void RefreshHardwareAndBoardSelectionsAfterDraftChange() =>
            this.RefreshHardwareAndBoardSelectionsAfterMainExcelSync();

        // ###########################################################################################
        // Reloads the board on screen after board images or KiCad data were imported into a draft,
        // but ONLY when the imported board is the one currently selected - importing into some
        // other board must not yank the user's current board out from under them.
        //
        // A reload is genuinely needed rather than a refresh: a newly imported image adds a
        // Schematics row (so the thumbnail list changes) and newly imported KiCad files are only
        // discovered when the board's KiCad paths are resolved again.
        // ###########################################################################################
        internal void ReloadCurrentBoardAfterDraftFileImport(string excelDataFile)
        {
            var current = this.GetCurrentBoardEntry();

            if (current == null ||
                !string.Equals(current.ExcelDataFile, excelDataFile, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            this.ReloadCurrentBoardFromDisk(string.Empty);
        }

        // ###########################################################################################
        // Creates the board's draft folder, with a real board workbook inside it. Returns false and
        // logs when anything fails - a half-created board is worse than none, so the caller stops
        // rather than navigating to something that may not load.
        //
        // *** AND SAYS WHY (code review, 2026-11-02). *** The dialog has closed by now, so with only a
        // log line nothing appeared, nothing was said and the names typed were gone. On the tab's
        // problem line, as a board's first draft says it (Main.FirstDraft.cs).
        //
        // *** IT IS A BOARD FOLDER NOW, NOT A Files/ FOLDER PLUS draft.json (Phase 6, 2026-09-23).
        // *** This used to create the folder, an empty Files/ subfolder for images to land in, and
        // a draft.json holding a registration and eleven empty sections. The contributor opening it
        // by hand found a shape that looked nothing like the board it was a draft of - and could
        // not open the board at all, because there was no workbook.
        //
        // DraftSeeder.CreateNewBoard writes the workbook (headers and sheet names, every section
        // empty) plus the marker carrying the registration. That workbook is hand-editable from the
        // moment it exists, which is the whole point of the change.
        //
        // NOTE Phase 2 explicitly rejected writing an .xlsx under Drafts/. That reasoning was about
        // an EMPTY placeholder sitting alongside draft.json - two mechanisms for one job. This
        // replaces draft.json rather than joining it; see DraftSeeder's own header.
        // ###########################################################################################
        internal bool TryCreateNewBoard(NewBoardRegistration registration)
        {
            DraftSeedResult result = DraftSeeder.CreateNewBoard(DraftManager.DraftsRoot, registration);

            if (!result.Created)
            {
                Logger.Warning(
                    $"Could not create the new board [{registration.ExcelDataFile}] - [{result.Reason}]");

                this.TabDrafts.ShowDraftProblem($"[{registration.HardwareName}] / [{registration.BoardName}] was not created. {result.Reason}");

                return false;
            }

            Logger.Info(
                $"Created new board [{registration.HardwareName}] / [{registration.BoardName}] " +
                $"at [{result.BoardFolder}]");

            return true;
        }

        // ###########################################################################################
        // Selects a board in the hardware/board drop-downs, which runs the ordinary board load for
        // it - a board just created, or one picked in the Contribute tab's "My drafts".
        //
        // Hardware is switched first so OnHardwareSelectionChanged has repopulated BoardComboBox's
        // items before the board is set, and _pendingBoardSelectionOverride makes that switch land
        // on the board directly - exactly the sequence ActivateWorkbook already uses, and for the
        // same reasons its own comment gives.
        // ###########################################################################################
        internal void SelectBoard(HardwareBoardEntry entry) => this.SelectBoard(entry.HardwareName, entry.BoardName);

        private void SelectBoard(string hardwareName, string boardName)
        {
            // A picture tool on keeps its board (RefusesAnotherBoardForTool).
            if (this.RefusesAnotherBoardForTool($"{hardwareName}|{boardName}"))
            {
                return;
            }

            var currentHardware = this.HardwareComboBox.SelectedItem as string;

            if (!string.Equals(currentHardware, hardwareName, StringComparison.OrdinalIgnoreCase))
            {
                this._pendingBoardSelectionOverride = boardName;
                this.HardwareComboBox.SelectedItem = hardwareName;
            }

            this.BoardComboBox.SelectedItem = boardName;
        }
    }
}
