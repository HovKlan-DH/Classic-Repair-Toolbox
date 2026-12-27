using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT;
using Handlers.DataHandling;
using Handlers.Online;

namespace ClassicRepairToolbox.Tests.Ui;

// TabDrafts.RefreshDrafts - listing every board with a local draft (NewContributeStrategy.md
// Phase 2, session 2b, task 7) and the empty-state fallback. Drives DraftManager's real static
// state via LoadFrom (its own test seam), and TabDrafts.HardwareBoardsOverrideForTests to avoid
// needing a real main Excel workbook loaded through DataManager - the same override-then-real
// pattern TabWorkbooks.BoardKeyOverrideForTests uses, for the same reason.
[Collection("HeadlessUi")]
public sealed class TabDraftsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public TabDraftsTests()
    {
        DraftManager.LoadFrom(Path.Combine(this.thisWorkspace.Root, "Drafts"));
    }

    public void Dispose()
    {
        DraftManager.LoadFrom(string.Empty);

        // The drift tests below point DataManager at the workspace so a relative ExcelDataFile
        // resolves to a real board workbook. Reset it so a temp path never outlives this class -
        // collections never run in parallel (xunit.runner.json), so the "DataManager" collection
        // cannot be running concurrently, but a stale root would still confuse whatever ran next.
        DataManager.LoadFrom(this.thisWorkspace.Root, "does-not-exist.xlsx");

        this.thisWorkspace.Dispose();
    }

    private static HardwareBoardEntry BoardEntry(string hardware, string board, string excelDataFile) => new()
    {
        HardwareName = hardware,
        BoardName = board,
        ExcelDataFile = excelDataFile
    };

    // ###########################################################################################
    // *** A DRAFT IS A BOARD FOLDER NOW, so these helpers write one (Phase 6, 2026-09-23). ***
    //
    // They used to save a BoardDraft holding N delta rows, and the tab counted those rows for
    // its "N rows changed" chip. The chip is now DERIVED by comparing the draft workbook against
    // the published one, so a test wanting a count of N has to create a genuine difference of N
    // rows - which is what WriteDraftWithChanges does: it publishes an empty board and drafts one
    // holding N components, so every one of them reads as an addition.
    //
    // baseRevision drives the drift check and is written into the marker, where it now lives.
    // ###########################################################################################
    private static void WriteDraftWithChanges(
        string excelDataFile,
        int rowCount = 1,
        string baseRevision = "",
        NewBoardRegistration? registration = null)
    {
        var board = new BoardData();
        for (int i = 0; i < rowCount; i++)
        {
            // With a category - a component without one is a warning of its own (component.no_category).
            board.Components.Add(new ComponentEntry { BoardLabel = $"U{i}", Category = "IC" });
        }

        string workbook = DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, excelDataFile);
        Directory.CreateDirectory(Path.GetDirectoryName(workbook)!);
        CachedWorkbooks.Write(workbook, board);

        DraftMarkerStore.Save(
            DraftFolderLayout.GetMarkerPath(DraftManager.DraftsRoot, excelDataFile),
            new DraftMarker
            {
                BoardKey = excelDataFile,
                BaseRevision = baseRevision,
                NewBoard = registration,
            });
    }

    // With no drafts, "My drafts" says there are none and offers nothing (CRT 4.0 step 2 - it was
    // the Drafts tab's list and its empty state).
    [Fact]
    public void With_no_drafts_at_all_My_drafts_says_none_and_is_off()
    {
        UiTest.Run(() =>
        {
            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", "Commodore/C64/250407/Data.xlsx")
            };

            tab.RefreshDrafts();

            ComboBox myDrafts = tab.GetControl<ComboBox>("MyDraftsComboBox");

            Assert.Empty(tab.Drafts);
            Assert.Equal("No drafts yet", myDrafts.PlaceholderText);
            Assert.False(myDrafts.IsEnabled);
        });
    }

    [Fact]
    public void A_drafted_board_is_in_My_drafts()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            ComboBox myDrafts = tab.GetControl<ComboBox>("MyDraftsComboBox");

            var item = Assert.Single(tab.Drafts);
            Assert.Equal("Commodore 64 - 250407", item.DisplayName);
            Assert.Same(item, Assert.Single(myDrafts.ItemsSource!.Cast<DraftListItem>()));
            Assert.Equal("My drafts (1)", myDrafts.PlaceholderText);
            Assert.True(myDrafts.IsEnabled);
        });
    }

    [Fact]
    public void A_board_with_no_draft_is_not_listed_alongside_one_that_has_one()
    {
        UiTest.Run(() =>
        {
            string withDraft = "Commodore/C64/250407/Data.xlsx";
            string withoutDraft = "Commodore/C64/250425/Data.xlsx";
            WriteDraftWithChanges(withDraft);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", withDraft),
                BoardEntry("Commodore 64", "250425", withoutDraft)
            };

            tab.RefreshDrafts();

            var item = Assert.Single(tab.Drafts);
            Assert.Equal("Commodore 64 - 250407", item.DisplayName);
        });
    }

    [Fact]
    public void The_row_summary_counts_every_changed_row_across_all_sections()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 3);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Equal("3 rows changed", Assert.Single(tab.Drafts).RowSummary);
        });
    }

    [Fact]
    public void A_single_changed_row_reads_in_the_singular()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 1);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Equal("1 row changed", Assert.Single(tab.Drafts).RowSummary);
        });
    }

    [Fact]
    public void Multiple_drafted_boards_are_sorted_by_their_short_hardware_board_label()
    {
        // ShortHardwareBoardLabel is "<segments[^3]>/<segments[^2]>" of ExcelDataFile - the
        // immediate two folders above the file itself (HardwareFolder/BoardFolder), NOT
        // HardwareName/BoardName (the main Excel sheet's own display names, which is what
        // DisplayName below reads). Varying only the topmost path segment (as an earlier version
        // of this test did) left both fixtures sharing the same last-two-segments label and
        // proved nothing about sort order - the board FOLDER name is what has to differ.
        UiTest.Run(() =>
        {
            string zBoard = "Commodore/Zeta board/rev1/Data.xlsx";
            string aBoard = "Commodore/Alpha board/rev1/Data.xlsx";
            WriteDraftWithChanges(zBoard);
            WriteDraftWithChanges(aBoard);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore", "Zeta board", zBoard),
                BoardEntry("Commodore", "Alpha board", aBoard)
            };

            tab.RefreshDrafts();

            Assert.Equal(2, tab.Drafts.Count);
            Assert.Equal("Commodore - Alpha board", tab.Drafts[0].DisplayName);
            Assert.Equal("Commodore - Zeta board", tab.Drafts[1].DisplayName);
        });
    }

    // ------------------------------------ A board that exists only as a draft (task 9)

    private static NewBoardRegistration NewRegistration(string excelDataFile) => new()
    {
        HardwareName = "Commodore 64",
        BoardName = "MyBoard",
        ExcelDataFile = excelDataFile,
    };

    // The IsEmpty fix proven at the UI layer: a board created through "Add a new board" has zero
    // rows in every section, and if it did not count as a draft it would never be listed here -
    // which is also the only place it could be discarded from.
    [Fact]
    public void A_newly_created_board_with_no_rows_at_all_is_still_listed()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/MyBoard/Data C64 MyBoard.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 0, registration: NewRegistration(excelDataFile));

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "MyBoard", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Single(tab.Drafts);
            Assert.Equal("Commodore 64 - MyBoard", tab.Drafts[0].DisplayName);
        });
    }

    // "0 rows changed" would be actively misleading on a brand-new board: nothing was CHANGED
    // because the whole board is new, and the count says nothing about what was actually made.
    [Fact]
    public void A_newly_created_board_is_described_as_new_rather_than_by_a_row_count()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/MyBoard/Data C64 MyBoard.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 0, registration: NewRegistration(excelDataFile));

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "MyBoard", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Equal("New board", tab.Drafts[0].RowSummary);
        });
    }

    // ###########################################################################################
    // Owner request, 2026-11-04: "New board, 3503 rows so far - I do not think we need this text at all".
    // "My drafts" and the Submit dialog still say it is new, without a count; the header says nothing - the
    // notice under it says what it is. A published board's "N rows changed" stays.
    // ###########################################################################################
    [Fact]
    public void A_new_board_that_has_been_worked_on_counts_no_rows_and_its_header_says_nothing_of_it()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/MyBoard/Data C64 MyBoard.xlsx";
            WriteDraftWithChanges(
                excelDataFile,
                rowCount: 1,
                registration: NewRegistration(excelDataFile));

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "MyBoard", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Equal("New board", tab.Drafts[0].RowSummary);
            Assert.Equal(string.Empty, tab.Drafts[0].HeaderSummary);
            Assert.False(tab.Drafts[0].HasHeaderSummary);
        });
    }

    // An ordinary draft over a synced board keeps the original wording - what it lists really is
    // a set of changes to a board that already exists.
    [Fact]
    public void An_ordinary_draft_still_reads_as_rows_changed()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 2);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            Assert.Equal("2 rows changed", tab.Drafts[0].RowSummary);
        });
    }

    // ------------------------------------------------------ The drift warning (session 2d)

    // A board path unique to each test. BoardDataReader's load cache is a PROCESS-WIDE static keyed
    // by the ExcelDataFile string, and this class is not in the "BoardData" collection that clears
    // it - so a shared path would let one test's cached revision leak into another's answer. A
    // fresh path per test is a guaranteed cache miss, the same reasoning (and the same fix)
    // DataManagerDraftOverlayTests documents for itself.
    private readonly string thisExcelDataFile =
        $"Commodore/C64/{Guid.NewGuid():N}/board.json";

    // Drift needs a real board workbook on disk to read an official revision from, plus a draft
    // recording a different base. DataManager is pointed at the workspace so the relative
    // ExcelDataFile resolves.
    private string WriteBoardWithRevision(string excelDataFile, string revisionDate)
    {
        string path = Path.Combine(
            this.thisWorkspace.Root,
            excelDataFile.Replace('/', Path.DirectorySeparatorChar));

        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        BoardWorkbookBuilder.WriteCompleteBoard(path, revisionDate);

        DataManager.LoadFrom(this.thisWorkspace.Root, "does-not-exist.xlsx");

        return path;
    }

    // The base revision drives the drift check, and since Phase 6 it lives in the MARKER
    // rather than in the draft's own rows.
    private static void WriteDraftBasedOn(string excelDataFile, string baseRevision) =>
        WriteDraftWithChanges(excelDataFile, rowCount: 1, baseRevision: baseRevision);

    private TabDrafts BuildTabFor(string excelDataFile, string hardware = "Commodore 64", string board = "250407")
    {
        var tab = new TabDrafts();
        tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
        {
            BoardEntry(hardware, board, excelDataFile)
        };

        tab.RefreshDrafts();
        return tab;
    }

    [Fact]
    public void A_draft_whose_board_has_been_updated_officially_is_flagged()
    {
        UiTest.Run(() =>
        {
            string ExcelDataFile = this.thisExcelDataFile;
            this.WriteBoardWithRevision(ExcelDataFile, "2026-August-21");
            WriteDraftBasedOn(ExcelDataFile, "2026-May-12");

            var tab = this.BuildTabFor(ExcelDataFile);

            var item = Assert.Single(tab.Drafts);
            Assert.True(item.HasDrift);
            Assert.Contains("has been updated", item.DriftSummary);

            // *** NOT "YOUR EDITS ARE STILL APPLIED" ANY MORE (code review, 2026-10-13). *** That was
            // untrue: a draft is a complete copy and does not get the update by itself. A draft
            // without a base (this one has none) is told it lacks the update.
            Assert.Contains("does not have the update", item.DriftSummary);
            Assert.DoesNotContain("still applied", item.DriftSummary);
        });
    }

    // Worded to match what the data supports: when an ORDER could not be established, the message
    // must say "changed", never "updated".
    [Fact]
    public void An_unorderable_revision_difference_says_changed_rather_than_updated()
    {
        UiTest.Run(() =>
        {
            string ExcelDataFile = this.thisExcelDataFile;
            this.WriteBoardWithRevision(ExcelDataFile, "revision two");
            WriteDraftBasedOn(ExcelDataFile, "revision one");

            var item = Assert.Single(this.BuildTabFor(ExcelDataFile).Drafts);

            Assert.True(item.HasDrift);
            Assert.Contains("has changed", item.DriftSummary);
            Assert.DoesNotContain("has been updated", item.DriftSummary);
        });
    }

    [Fact]
    public void A_draft_started_from_the_current_revision_is_not_flagged()
    {
        UiTest.Run(() =>
        {
            string ExcelDataFile = this.thisExcelDataFile;
            this.WriteBoardWithRevision(ExcelDataFile, "2026-August-21");
            WriteDraftBasedOn(ExcelDataFile, "2026-August-21");

            var item = Assert.Single(this.BuildTabFor(ExcelDataFile).Drafts);

            Assert.False(item.HasDrift);
            Assert.Equal(string.Empty, item.DriftSummary);
        });
    }

    // A draft written before every save path recorded a base revision. An unrecorded base is not
    // evidence of drift, so it must stay silent rather than warn on a guess.
    [Fact]
    public void A_draft_with_no_recorded_base_revision_is_not_flagged()
    {
        UiTest.Run(() =>
        {
            string ExcelDataFile = this.thisExcelDataFile;
            this.WriteBoardWithRevision(ExcelDataFile, "2026-August-21");
            WriteDraftBasedOn(ExcelDataFile, string.Empty);

            Assert.False(Assert.Single(this.BuildTabFor(ExcelDataFile).Drafts).HasDrift);
        });
    }

    // A board that exists only as a draft has no official counterpart at all, so drift is
    // meaningless for it - and its blank base revision is deliberate, not legacy.
    [Fact]
    public void A_draft_only_board_is_never_flagged_as_drifted()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/MyBoard/Data C64 MyBoard.xlsx";
            WriteDraftWithChanges(excelDataFile, rowCount: 0, registration: NewRegistration(excelDataFile));

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                new()
                {
                    HardwareName = "Commodore 64",
                    BoardName = "MyBoard",
                    ExcelDataFile = excelDataFile,
                    IsDraftOnly = true,
                }
            };

            tab.RefreshDrafts();

            Assert.False(Assert.Single(tab.Drafts).HasDrift);
        });
    }

    // The button has to be here as well as on the Contribute tab - this is where someone already
    // working on drafts looks for it.
    [Fact]
    public void The_tab_offers_a_button_to_add_a_new_board()
    {
        UiTest.Run(() =>
        {
            var tab = new TabDrafts();

            var button = tab.GetControl<Button>("AddNewBoardButton");

            Assert.NotNull(button);
            Assert.Equal("Add a new board", button.Content);
        });
    }

    // Offered unconditionally, including before anything has ever been sent: the window's own
    // empty state teaches what will appear there, whereas a button that materialises only after
    // the first submission is one nobody finds until they no longer need telling.
    [Fact]
    public void The_tab_offers_a_my_submissions_button_even_with_no_drafts()
    {
        UiTest.Run(() =>
        {
            var tab = new TabDrafts();

            var button = tab.GetControl<Button>("MySubmissionsButton");

            Assert.NotNull(button);
            Assert.True(button.IsEnabled);

            // *** THE LABEL MOVED INSIDE THE BUTTON when the unread badge was added. *** Content
            // is a StackPanel now, not a string, so this reads the label out of it rather than
            // off Content - the words a contributor sees are unchanged, and that is what this
            // test was always about.
            Assert.Equal("My submissions", TabDraftsTests.LabelOf(button));
        });
    }

    // Pulls the visible label out of a button whose Content is a panel. Returns the FIRST
    // TextBlock, which is the label; the badge's own count sits in a later one.
    private static string LabelOf(Button button) =>
        (button.Content as Panel)?
            .Children
            .OfType<TextBlock>()
            .FirstOrDefault()?
            .Text
        ?? button.Content as string
        ?? string.Empty;

    // ###########################################################################################
    // THE UNREAD-FEEDBACK BADGE on the My submissions button.
    //
    // *** WHY IT EXISTS: a comment nobody notices is a comment nobody reads. *** Contributing
    // needs no account, so the maintainer's sentence is the whole channel back to the contributor,
    // and it lived behind a button nobody had a reason to press. Somebody could be asked for
    // changes and never find out.
    //
    // Driven through UnreadCommentCountOverrideForTests rather than the real receipts store,
    // which is a static singleton reading the user's own AppData folder.
    // ###########################################################################################

    [Fact]
    public void The_badge_is_HIDDEN_when_there_is_no_unread_feedback()
    {
        UiTest.Run(() =>
        {
            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [],
                UnreadCommentCountOverrideForTests = 0
            };

            tab.RefreshDrafts();

            // The ordinary button must look exactly as it did before this feature existed.
            Assert.False(tab.GetControl<Border>("MySubmissionsBadge").IsVisible);
        });
    }

    [Fact]
    public void The_badge_SHOWS_THE_COUNT_when_a_maintainer_has_said_something_unread()
    {
        UiTest.Run(() =>
        {
            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [],
                UnreadCommentCountOverrideForTests = 2
            };

            tab.RefreshDrafts();

            Assert.True(tab.GetControl<Border>("MySubmissionsBadge").IsVisible);

            // The NUMBER matters, not just that something appeared: "(2)" tells the contributor
            // two different submissions want attention, which is what decides whether they open
            // the window now or later.
            Assert.Equal("2", tab.GetControl<TextBlock>("MySubmissionsBadgeText").Text);
        });
    }

    [Fact]
    public void With_NO_DRAFTS_but_unread_feedback_My_submissions_says_so()
    {
        UiTest.Run(() =>
        {
            // A contributor who submitted and then discarded their draft must still see the reply:
            // the tab is always on screen since CRT 4.0 step 2, and "My submissions" carries the count.
            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [],
                UnreadCommentCountOverrideForTests = 1
            };

            tab.RefreshDrafts();

            Assert.True(tab.GetControl<Border>("MySubmissionsBadge").IsVisible);
            Assert.Equal("1", tab.GetControl<TextBlock>("MySubmissionsBadgeText").Text);
        });
    }

    [Fact]
    public void With_no_drafts_and_NO_feedback_there_is_no_badge()
    {
        UiTest.Run(() =>
        {
            // Somebody who has never contributed sees no count of anything.
            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [],
                UnreadCommentCountOverrideForTests = 0
            };

            tab.RefreshDrafts();

            Assert.False(tab.GetControl<Border>("MySubmissionsBadge").IsVisible);
            Assert.Equal("No drafts yet", tab.GetControl<ComboBox>("MyDraftsComboBox").PlaceholderText);
        });
    }

    // ###########################################################################################
    // THE SUBMIT BUTTON (Phase 4) - sending a draft for review.
    //
    // The click itself opens a modal that talks to a real server, so these tests assert on the
    // row model the button is bound to (CanSubmit / SubmitTooltip / SubmitCommand) rather than
    // pressing it - the same division ConfigurationHelpIconTests documents for a button whose
    // handler reaches outside the app.
    // ###########################################################################################

    [Fact]
    public void A_draft_with_rows_can_be_submitted()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            DraftListItem row = Assert.Single(tab.Drafts);

            Assert.True(row.CanSubmit);
            Assert.NotNull(row.SubmitCommand);
            Assert.True(row.SubmitCommand.CanExecute(null));
        });
    }

    // ###########################################################################################
    // A board registered but not yet filled in is a REAL state, not a theoretical one: "Add a new
    // board" creates the registration, and this tab lists it from that moment. Submitting it
    // would put an empty board in front of a maintainer, so the button is disabled and says why.
    //
    // Disabled rather than hidden, deliberately - an action that disappears reads as the app
    // having lost it, and the tooltip is where the reason can actually be given.
    // ###########################################################################################
    [Fact]
    public void A_brand_new_board_with_nothing_in_it_yet_cannot_be_submitted_and_says_why()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data C64 250407.xlsx";

            // A draft is listed because the MARKER exists, so a brand-new board with nothing in
            // it yet still gets a row - which is the only surface it can be discarded from.
            WriteDraftWithChanges(
                excelDataFile,
                rowCount: 0,
                registration: new NewBoardRegistration
                {
                    HardwareName = "C64",
                    BoardName = "250407",
                    ExcelDataFile = excelDataFile,
                });

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("C64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            DraftListItem row = Assert.Single(tab.Drafts);

            Assert.False(row.CanSubmit);
            Assert.Contains("nothing to send yet", row.SubmitTooltip);
        });
    }

    // Drift must NOT block submitting. The server diffs against the base revision itself, and
    // refusing to send while the official data has moved would strand a contributor behind a
    // change somebody else made.
    [Fact]
    public void A_draft_whose_official_data_has_moved_can_still_be_submitted()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";

            WriteDraftWithChanges(excelDataFile, rowCount: 1, baseRevision: "2026-01-01");

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            DraftListItem row = Assert.Single(tab.Drafts);

            Assert.True(row.CanSubmit);
        });
    }

    // ###########################################################################################
    // THE BINDING ITSELF, through a real layout pass.
    //
    // Every test above reads the row MODEL, which proves the rule and not the wiring: a correct
    // CanSubmit bound to the wrong property, or to a button that is not there, ships broken and
    // every one of them still passes. Avalonia tolerates a failed binding silently (the same trap
    // CLAUDE.md records for a missing StaticResource key), so the only way to know the button is
    // really gated is to build the row and read the Button that comes out.
    //
    // This is also what catches the column count: the row Grid was widened from four columns to
    // five to make space, and a Submit button left at the Discard button's index would sit on top
    // of it rather than beside it.
    // ###########################################################################################
    [Fact]
    public void The_rendered_row_really_carries_a_Submit_button_that_is_gated_by_CanSubmit()
    {
        UiTest.Run(() =>
        {
            string withRows = "Commodore/C64/250407/Data.xlsx";
            string empty = "Commodore/VIC20/250408/Data VIC20 250408.xlsx";

            WriteDraftWithChanges(withRows);

            WriteDraftWithChanges(
                empty,
                rowCount: 0,
                registration: new NewBoardRegistration
                {
                    HardwareName = "VIC20",
                    BoardName = "250408",
                    ExcelDataFile = empty,
                });

            HardwareBoardEntry boardWithRows = BoardEntry("Commodore 64", "250407", withRows);
            HardwareBoardEntry emptyBoard = BoardEntry("VIC20", "250408", empty);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = [boardWithRows, emptyBoard];
            tab.RefreshDrafts();

            var window = new Window { Content = tab, Width = 1100, Height = 600 };
            window.Show();

            // The header is the board shown's (CRT 4.0 step 2) - one Submit, for that board.
            Button SubmitShownFor(HardwareBoardEntry entry)
            {
                tab.ShowBoard(entry, new BoardData(), "PAL", null);
                window.Measure(new Size(1100, 600));
                window.Arrange(new Rect(0, 0, 1100, 600));
                Dispatcher.UIThread.RunJobs();

                return Assert.Single(tab.GetVisualDescendants().OfType<Button>(), button => (button.Content as string) == "Submit");
            }

            // The draft WITH rows can be sent; the empty new board cannot.
            Assert.True(SubmitShownFor(boardWithRows).IsEnabled);
            Assert.False(SubmitShownFor(emptyBoard).IsEnabled);

            window.Close();
        });
    }

    // ###########################################################################################
    // *** THE HEADER'S BUTTONS EACH HAVE THEIR OWN PLACE (CRT 4.0 step 2, 2026-10-25). *** Asserted
    // on the RENDERED header for the same reason as the Submit test above: a button bound to the
    // wrong command, or left at another button's column index and drawn on top of it, passes every
    // model-level test. The board's pictures, KiCad data and table view are on the left now, never
    // on the header too.
    // ###########################################################################################
    [Fact]
    public void The_rendered_header_has_its_own_buttons_and_the_board_parts_are_on_the_left()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            HardwareBoardEntry entry = BoardEntry("Commodore 64", "250407", excelDataFile);
            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = [entry];
            tab.RefreshDrafts();
            tab.ShowBoard(entry, new BoardData(), "PAL", null);

            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            window.Measure(new Size(1300, 600));
            window.Arrange(new Rect(0, 0, 1300, 600));
            Dispatcher.UIThread.RunJobs();

            List<Button> buttons = tab.GetVisualDescendants().OfType<Button>().ToList();
            Button Named(string content) => Assert.Single(buttons, button => (button.Content as string) == content);

            DraftListItem row = Assert.Single(tab.Drafts);

            Assert.Same(row.ReviewChangesCommand, Named("Review changes").Command);
            Assert.Same(row.SubmitCommand, Named("Submit").Command);
            Assert.Same(row.DiscardCommand, Named("Discard draft").Command);

            // ###########################################################################################
            // ONE ROW OF BUTTONS (owner requests, 2026-10-30: "Saved", Undo and Redo on one line and four
            // buttons under them, "not aligned or anything"; 2026-11-04: "UI" and "Table" where Undo and
            // Redo were, "as these UI buttons are more important"): every button on one line, left to right
            // with none over another - "UI" and "Table", then Undo and Redo, set apart, before "Review
            // changes", Submit and "Discard draft".
            // ###########################################################################################
            List<Button> toolbar = new[] { "UI", "Table", "Undo", "Redo", "Review changes", "Submit", "Discard draft" }
                .Select(Named)
                .ToList();

            Point TopLeft(Button button) => button.TranslatePoint(new Point(0, 0), tab)!.Value;

            Assert.All(toolbar, button => Assert.True(button.Bounds.Width > 0, $"[{button.Content}] is not laid out"));
            Assert.All(toolbar, button => Assert.Equal(TopLeft(toolbar[0]).Y + toolbar[0].Bounds.Height / 2, TopLeft(button).Y + button.Bounds.Height / 2, 1));

            // From "Undo" on: "UI" and "Table" share a border line on purpose, held below.
            for (int i = 2; i < toolbar.Count; i++)
            {
                Assert.True(
                    TopLeft(toolbar[i]).X >= TopLeft(toolbar[i - 1]).X + toolbar[i - 1].Bounds.Width,
                    $"[{toolbar[i]}] should stand right of [{toolbar[i - 1]}], not on it");
            }

            // "View" says what the switch is, first of all; the switch is joined - one border line shared.
            StackPanel views = tab.GetControl<StackPanel>("ViewSwitch");
            TextBlock helper = Assert.Single(views.Children.OfType<TextBlock>());
            Assert.Equal("View", helper.Text);
            Assert.Equal(0, views.Children.IndexOf(helper));
            Assert.Empty(views.GetVisualDescendants().OfType<RadioButton>());
            Assert.Equal(TopLeft(Named("UI")).X + Named("UI").Bounds.Width - 1, TopLeft(Named("Table")).X, 1);

            Button redo = Named("Redo");
            Button review = Named("Review changes");
            Assert.True(
                TopLeft(review).X - (TopLeft(redo).X + redo.Bounds.Width) >= 24,
                "Undo and Redo should stand apart from the draft's own actions");

            // "What changed" is in that row too, shown only while the published board moved.
            Assert.False(Named("What changed").IsVisible);

            Assert.DoesNotContain(buttons, button => (button.Content as string) is "Edit in table format" or "Schematic images");
            Assert.True(tab.GetControl<Button>("PicturesNavButton").IsEffectivelyEnabled);

            window.Close();
        });
    }

    // The tooltip is the one place the no-account rule is stated where a contributor will actually
    // read it. It was the whole point of the Phase 4 rework: contributing must never ask anyone to
    // register, and a button offering to "submit" with no further word invites the assumption that
    // it will.
    [Fact]
    public void The_submit_tooltip_says_no_account_is_needed()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", excelDataFile)
            };

            tab.RefreshDrafts();

            string tooltip = Assert.Single(tab.Drafts).SubmitTooltip;

            Assert.Contains("do not need an account", tooltip);
            Assert.Contains("email address", tooltip);
        });
    }

    // ###########################################################################################
    // TABLE MODE - "Edit in table format" (owner request, 2026-09-24).
    //
    // The table itself is pinned by BoardTableEditorTests; these pin the TAB around it: that
    // opening one draft's table hides every other row but leaves `Drafts` whole (Main decides
    // whether this tab is shown at all from its count), and that the table's changes are never lost
    // without the contributor saying so: since CRT 4.0 step 1 (2026-10-25) the table saves itself,
    // and closing it saves what still waits; only a save that cannot be made asks. The prompt is
    // answered through UnsavedTableEditsAnswerForTests - the real window would block on ShowDialog.
    // ###########################################################################################
    private const string TableBoardA = "Commodore/C64/250407/Data.xlsx";
    private const string TableBoardB = "Commodore/C64/250425/Data.xlsx";

    private static TabDrafts TabWithTwoDrafts()
    {
        WriteDraftWithChanges(TabDraftsTests.TableBoardA);
        WriteDraftWithChanges(TabDraftsTests.TableBoardB);

        var tab = new TabDrafts
        {
            HardwareBoardsOverrideForTests = new List<HardwareBoardEntry>
            {
                BoardEntry("Commodore 64", "250407", TabDraftsTests.TableBoardA),
                BoardEntry("Commodore 64", "250425", TabDraftsTests.TableBoardB),
            },

            // Nothing published to colour against - these tests are about the tab, not colours.
            PublishedBoardOverrideForTests = _ => null,
        };

        tab.RefreshDrafts();

        return tab;
    }

    private static HardwareBoardEntry EntryA(TabDrafts tab) =>
        tab.HardwareBoardsOverrideForTests!.First(entry => entry.ExcelDataFile == TabDraftsTests.TableBoardA);

    // The draft row the tab's header SHOWS (CRT 4.0 step 2): the table's draft, else the board
    // shown's - none when neither has one.
    private static DraftListItem? HeaderRow(TabDrafts tab)
    {
        ContentControl header = tab.GetControl<ContentControl>("CurrentDraftRow");
        return header.IsVisible ? header.Content as DraftListItem : null;
    }

    // Types into the open table's first component, leaving a change the draft has not saved yet.
    private static void MakeUnsavedEdit(TabDrafts tab, string text = "Typed in the table")
    {
        BoardTableEditor editor = tab.GetControl<BoardTableEditor>("TableEditor");
        BoardTableSheet components = editor.DocumentForTests!.FindSheet(BoardWorkbookSchema.SheetComponents)!;
        int friendlyName = components.Columns.ToList().IndexOf(BoardWorkbookSchema.ColFriendlyName);

        components.Rows[0].Cells[friendlyName].Text = text;
        Assert.True(tab.HasUnsavedTableEdits);
    }

    private static string FirstFriendlyNameOnDisk(string excelDataFile) =>
        DraftWorkbookStore.LoadDraftBoard(DraftManager.DraftsRoot, excelDataFile)!.Components[0].FriendlyName;

    [Fact]
    public void While_no_table_is_open_no_row_is_marked_open_and_the_start_panel_shows()
    {
        UiTest.Run(() =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            tab.ShowBoard(EntryA(tab), new BoardData(), "PAL", null);

            Assert.All(tab.Drafts, row => Assert.False(row.IsTableOpen));
            Assert.False(tab.GetControl<BoardTableEditor>("TableEditor").IsVisible);
            Assert.True(tab.GetControl<StackPanel>("StartPanel").IsVisible);
            Assert.Contains("Selected", tab.GetControl<Button>("UiViewButton").Classes);
        });
    }

    // ###########################################################################################
    // *** SUBMIT WITH AN ERROR SENDS NOTHING AND OPENS THE TABLE ON IT (owner request, 2026-10-02:
    // "All error should be fixed before submission can be done"). *** The board a submit would
    // send is checked with the table's own rules; with an error, the draft's table opens showing
    // only the rows with errors - on the sheet that has them - and says why nothing was sent.
    // ###########################################################################################
    // ###########################################################################################
    // *** THE CHECKS RUN UNDER THE OVERLAY, OFF THE UI THREAD (code review, 2026-11-02). *** Submit ran
    // them on the UI thread with no wait shown, a file lookup per file the board cites - the other drafts
    // already went through Task.Run. Back here before it has finished, with the overlay up.
    // ###########################################################################################
    [Fact]
    public async Task Submit_checks_the_board_under_the_overlay_and_leaves_the_UI_thread_free()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var overlay = new BusyOverlay();
            var host = new Window { Content = new Grid { Children = { tab, overlay } }, Width = 1300, Height = 600 };
            host.Show();

            var board = new BoardData { Components = [new ComponentEntry { BoardLabel = "U0", Category = "IC" }] };
            CachedWorkbooks.Write(DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA), board);

            // The check held on its pool thread: a board this small is checked at once, and on a busy machine
            // it ended before the test looked (CI, 2026-11-09) - no proof of anything either way.
            var hold = new TaskCompletionSource();
            tab.HoldErrorCheckForTests = hold.Task;

            Task<bool> stopping = tab.StopForErrorsAsync(EntryA(tab), board);

            Assert.False(stopping.IsCompleted);
            Assert.True(overlay.IsBusy);

            hold.SetResult();
            Assert.False(await stopping);
            Assert.False(overlay.IsBusy);

            host.Close();
        });
    }

    // ###########################################################################################
    // In the "UI" view the table is NOT opened any more (owner request, 2026-11-13: "use the current view as-is, and then
    // navigate to the problem"): the error's component opens on its page, and the tab's line says why nothing was sent.
    // TabDraftsEntriesTests holds where it goes in both views.
    // ###########################################################################################
    [Fact]
    public async Task Submit_with_an_error_sends_nothing_and_stays_in_the_UI_view()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();

            var board = new BoardData
            {
                Components = [new ComponentEntry { BoardLabel = "U0", Category = "IC" }],
                ComponentLinks = [new ComponentLinkEntry { BoardLabel = "U0", Name = "Bad", Url = "ftp://example.com" }]
            };

            CachedWorkbooks.Write(DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA), board);
            tab.ShowBoard(EntryA(tab), board, "PAL", null);

            Assert.True(await tab.StopForErrorsAsync(EntryA(tab), board));

            // The component's open is part of the check's own work (ShowErrorsBeforeSubmitAsync awaits it), so it has ended
            // here - nothing of it runs into the next test. Polled for three seconds until 2026-12-07 (code review: what a
            // slow runner can run past).
            Dispatcher.UIThread.RunJobs();

            Assert.True(tab.IsComponentOpen);
            Assert.False(tab.IsTableOpen);
            Assert.StartsWith("This draft has 1 error to fix", tab.DraftProblemForTests, StringComparison.Ordinal);
        });
    }

    // ###########################################################################################
    // *** A DRAFT'S ROW SAYS WHAT IS WRONG WITH IT - AND FOLLOWS AN EDIT MADE IN EXCEL (owner report,
    // 2026-10-02: "It must check for errors when creating the draft, and if the board changes
    // "offline", outside of app"). *** The table's own checks, on the row: a component marked on no
    // schematic is a warning. Then the workbook is changed behind CRT's back, as Excel would, and
    // SHOWING the tab - a TabControl attaches it - reads the list again and finds the new error.
    // ###########################################################################################
    [Fact]
    public void A_drafts_row_counts_its_problems_and_showing_the_tab_reads_an_Excel_edit()
    {
        UiTest.Run(() =>
        {
            TabDrafts tab = TabWithTwoDrafts();

            DraftListItem Row() => tab.Drafts.Single(row => row.ExcelDataFile == TabDraftsTests.TableBoardA);

            Assert.False(Row().HasErrors);
            Assert.True(Row().HasWarnings);
            Assert.Equal("1 warning", Row().WarningsText);

            string workbook = DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA);
            CachedWorkbooks.Write(workbook, new BoardData
            {
                Components = [new ComponentEntry { BoardLabel = "U0", Category = "IC" }],
                ComponentLinks = [new ComponentLinkEntry { BoardLabel = "U0", Name = "Bad", Url = "ftp://example.com" }]
            });
            File.SetLastWriteTimeUtc(workbook, DateTime.UtcNow.AddMinutes(1));

            // Not until the tab is shown - nothing in CRT changed the draft.
            Assert.False(Row().HasErrors);

            var window = new Window { Content = tab, Width = 1200, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Assert.True(Row().HasErrors);
            Assert.Equal("1 error", Row().ErrorsText);
            Assert.Contains("1 error to fix first", Row().SubmitTooltip, StringComparison.Ordinal);

            window.Close();
        });
    }

    // A warning never stops a submit - only an error, which the server would refuse anyway.
    [Fact]
    public async Task Submit_with_only_warnings_goes_ahead()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();

            // U0 is marked on no schematic: a warning.
            var board = new BoardData { Components = [new ComponentEntry { BoardLabel = "U0", Category = "IC" }] };

            Assert.False(await tab.StopForErrorsAsync(EntryA(tab), board));
            Assert.False(tab.IsTableOpen);
        });
    }

    // ###########################################################################################
    // *** A CELL STILL BEING TYPED IN COUNTS WHEN CRT IS QUIT (code review, 2026-10-13). *** The grid
    // does not commit when focus moves outside it, so quitting saw no change and closed without a
    // word - the typed value was gone. The check commits the cell first - and the table saves it,
    // asking nothing (CRT 4.0 step 1).
    // ###########################################################################################
    [Fact]
    public async Task Quitting_with_a_drafts_cell_still_in_its_editor_counts_it_and_saves_it()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var window = new Window { Content = tab, Width = 1300, Height = 800 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            await tab.OpenTableAsync(EntryA(tab));
            Dispatcher.UIThread.RunJobs();

            BoardTableEditor editor = tab.GetControl<BoardTableEditor>("TableEditor");
            DataGrid grid = editor.GetControl<DataGrid>("TableGrid");

            // The Components sheet - the draft's changed rows are there.
            BoardTableSheet sheet = editor.CommitAndGetDocument()!.Sheets.First(candidate => candidate.Rows.Any(row => !row.IsDeleted));
            editor.SelectSheet(sheet);
            Dispatcher.UIThread.RunJobs();

            editor.SelectCell(sheet.Rows.First(row => !row.IsDeleted), 0);
            grid.Focus();
            Assert.True(grid.BeginEdit());
            Dispatcher.UIThread.RunJobs();

            TextBox typing = grid.GetVisualDescendants().OfType<TextBox>().Single(box => box.IsFocused);
            typing.Text = typing.Text + " (typed)";

            Assert.False(tab.HasUnsavedTableEdits);

            var asked = new List<UnsavedTableEditsPrompt>();
            tab.UnsavedTableEditsAnswerForTests = prompt =>
            {
                asked.Add(prompt);
                return UnsavedTableEditsChoice.Cancel;
            };

            Assert.True(tab.CommitCellsAndHasUnsavedTableEdits());
            Assert.True(await tab.ConfirmLeavingTableAsync());
            Assert.Empty(asked);
            Assert.False(tab.HasUnsavedTableEdits);
            Assert.Contains(
                DraftWorkbookStore.LoadDraftBoard(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA)!.Components,
                component => component.BoardLabel.EndsWith(" (typed)", StringComparison.Ordinal));

            window.Close();
        });
    }

    // ###########################################################################################
    // *** SUBMIT MAKES THE DEEP CAPTURES' SCREENS OF THE DRAFT AS ITS EDITORS HOLD IT (code review loop, 2026-12-09). *** A view still in
    // the table's cell editor - the grid commits nothing as Submit is pressed - was handed over only by the very step naming the screens,
    // which found no screen made of it and named none: the capture went out with nothing everybody downloads.
    // ###########################################################################################
    [Fact]
    public async Task The_deep_capture_screens_are_made_of_a_view_still_typed_in_the_table()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var window = new Window { Content = tab, Width = 1300, Height = 800 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            const string Recording = "Scope baseline/U0_1.crtrec";
            string lying = Path.Combine(DraftFolderLayout.GetBoardFolder(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA), "Scope baseline", "U0_1.crtrec");
            Directory.CreateDirectory(Path.GetDirectoryName(lying)!);
            byte[] points = [.. Enumerable.Range(0, 5_000).Select(index => (byte)(index / 250 % 2 == 0 ? 50 : 175))];
            File.WriteAllBytes(lying, OscilloscopeRecording.Write(
                new OscilloscopeRecordingHeader
                {
                    Points = 5_000, MemoryPoints = 5_000, SecondsPerPoint = 1e-8, VoltsPerCode = 0.04, ZeroCode = 100,
                    SecondsPerDivision = 1e-6, VoltsPerDivision = 1, ScreenDivisions = 14, Coupling = "DC", TriggerSlope = "POS",
                },
                points));

            DraftSession session = DraftManager.Sessions.Get(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA)!;
            session.Apply("Recorded", content => content with
            {
                Board = content.Board.WithComponentSections(componentImages:
                    [new ComponentImageEntry { BoardLabel = "U0", Pin = "1", Name = "CLK", Recording = Recording, TimeDiv = "1us", VoltsDiv = "1V", TriggerLevelVolts = "1V" }]),
            });
            Assert.Equal(DraftWorkbookEditOutcome.Saved, await session.SaveAsync());

            await tab.OpenTableAsync(EntryA(tab));
            Dispatcher.UIThread.RunJobs();

            BoardTableEditor editor = tab.GetControl<BoardTableEditor>("TableEditor");
            DataGrid grid = editor.GetControl<DataGrid>("TableGrid");
            Assert.True(editor.ShowSheetPart(BoardWorkbookSchema.SheetComponentImages, BoardTableSheetPart.Baselines));
            Dispatcher.UIThread.RunJobs();

            BoardTableSheet sheet = editor.CommitAndGetDocument()!.Sheets.Single(candidate => candidate.Name == BoardWorkbookSchema.SheetComponentImages);
            editor.SelectCell(sheet.Rows.Single(row => !row.IsDeleted), sheet.Columns.ToList().IndexOf(BoardWorkbookSchema.ColThumbnailView));
            grid.Focus();
            Assert.True(grid.BeginEdit());
            Dispatcher.UIThread.RunJobs();

            string view = new RecordingView(5e-7, 1, 2.5, 0, 0).ToText();
            grid.GetVisualDescendants().OfType<TextBox>().Single(box => box.IsFocused).Text = view;

            await tab.MakeRecordingScreensAsync(EntryA(tab));

            ComponentImageEntry named = Assert.Single(session.Content.Board.ComponentImages);
            Assert.Equal((view, RecordingScreen.FileName), (named.ThumbnailView, named.RecordingScreen));

            window.Close();
        });
    }

    // ###########################################################################################
    // A SCREENS FILE THERE THAT CANNOT BE READ IS NO FILE OF NONE (code review loop, round 2): read as no screens, every capture whose
    // recording is not here - somebody else's - lost its screen in the step, and was published so. It holds screens nothing here can make
    // again (a later CRT's format, a file held for a moment): the board's go as they are, and no step is taken.
    // ###########################################################################################
    [Fact]
    public async Task A_screens_file_that_cannot_be_read_takes_no_screen_away()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();

            string lying = Path.Combine(
                DraftFolderLayout.GetBoardFolder(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA),
                RecordingScreen.FileName.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(lying)!);
            File.WriteAllText(lying, "{ \"formatVersion\": 99 }");

            DraftSession session = DraftManager.Sessions.Get(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA)!;
            session.Apply("Somebody else's", content => content with
            {
                Board = content.Board.WithComponentSections(componentImages:
                    [new ComponentImageEntry { BoardLabel = "U0", Pin = "1", Name = "CLK", Recording = "Scope baseline/U0_1.crtrec", RecordingScreen = RecordingScreen.FileName }]),
            });

            await tab.MakeRecordingScreensAsync(EntryA(tab));

            Assert.Equal(RecordingScreen.FileName, Assert.Single(session.Content.Board.ComponentImages).RecordingScreen);
            Assert.Equal("Somebody else's", session.UndoDescription);
        });
    }

    [Fact]
    public async Task Opening_the_table_shows_that_drafts_header_and_the_table_on_the_right()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            tab.ShowBoard(EntryA(tab), new BoardData(), "PAL", null);

            await tab.OpenTableAsync(EntryA(tab));

            DraftListItem shown = HeaderRow(tab)!;
            Assert.Equal(TabDraftsTests.TableBoardA, shown.ExcelDataFile);
            Assert.True(shown.IsTableOpen);
            Assert.Contains("Selected", tab.GetControl<Button>("TableViewButton").Classes);

            Assert.True(tab.GetControl<BoardTableEditor>("TableEditor").IsVisible);
            Assert.True(tab.GetControl<BoardTableEditor>("TableEditor").HasTable);
            Assert.False(tab.GetControl<StackPanel>("StartPanel").IsVisible);

            // Drafts itself still lists BOTH - "My drafts" and the drop-downs' chips read it.
            Assert.Equal(2, tab.Drafts.Count);
        });
    }

    // ###########################################################################################
    // *** THE TABLE NAMES THE SOURCE THE PUBLISHED BOARD CAME FROM (owner request, 2026-10-05). ***
    // "Published value" showing a value only the BETA source held yet was first taken for an
    // error. The tab hands the table the source the Configuration tab picks, for the changed cell's
    // tooltip and the file card alike - asserted through the real OpenTableAsync, since a document
    // test cannot see the tab forgetting to pass it.
    // ###########################################################################################
    [Theory]
    [InlineData(true, "BETA source value: CPU", "BETA source")]
    [InlineData(false, "Stable source value: CPU", "Stable source")]
    public async Task The_tables_changed_cell_and_file_card_name_the_data_source(bool betaSource, string tooltip, string cardLabel)
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            tab.BetaSourceOverrideForTests = betaSource;
            tab.PublishedBoardOverrideForTests = _ => new BoardData
            {
                Components = [new ComponentEntry { BoardLabel = "U0", FriendlyName = "CPU" }]
            };

            await tab.OpenTableAsync(EntryA(tab));

            BoardTableEditor editor = tab.GetControl<BoardTableEditor>("TableEditor");
            BoardTableSheet components = editor.DocumentForTests!.FindSheet(BoardWorkbookSchema.SheetComponents)!;
            int friendlyName = components.Columns.ToList().IndexOf(BoardWorkbookSchema.ColFriendlyName);

            Assert.Equal(tooltip, components.Rows.Single(row => !row.IsDeleted).Cells[friendlyName].ToolTip);
            Assert.Equal(cardLabel, editor.FileSource!.PublishedLabel);
        });
    }

    [Fact]
    public async Task In_table_mode_the_drafts_header_is_really_drawn_above_the_table()
    {
        // Measured, not just listed. A first version drew the open row at ZERO height (a
        // RowDefinitions collection replaced instead of changed): the row was there yet drawn
        // nowhere. The header and the way out ("UI") must be on screen with the table.
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            tab.ShowBoard(EntryA(tab), new BoardData(), "PAL", null);
            var window = new Window { Content = tab, Width = 1300, Height = 700 };
            window.Show();

            await tab.OpenTableAsync(EntryA(tab));
            Dispatcher.UIThread.RunJobs();

            ContentControl header = tab.GetControl<ContentControl>("CurrentDraftRow");
            BoardTableEditor editor = tab.GetControl<BoardTableEditor>("TableEditor");

            Assert.True(header.Bounds.Height > 0, $"The draft's header is {header.Bounds.Height}px tall");
            Assert.True(editor.Bounds.Height > header.Bounds.Height, "The table should take the rest of the height");
            Assert.True(editor.TranslatePoint(new Point(0, 0), tab)!.Value.Y >= header.TranslatePoint(new Point(0, header.Bounds.Height), tab)!.Value.Y,
                "The table should sit BELOW the header");

            Button wayOut = tab.GetControl<Button>("UiViewButton");
            Assert.DoesNotContain("Selected", wayOut.Classes);
            Assert.True(wayOut.Bounds.Height > 0);

            window.Close();
        });
    }

    [Fact]
    public async Task The_table_survives_a_refresh_of_the_list()
    {
        // Main refreshes this tab after every board load; that must not throw the table away.
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);

            tab.RefreshDrafts();

            Assert.True(tab.IsTableOpen);
            Assert.True(tab.HasUnsavedTableEdits);
            Assert.Equal(TabDraftsTests.TableBoardA, HeaderRow(tab)!.ExcelDataFile);
        });
    }

    [Fact]
    public async Task Closing_a_table_with_nothing_unsaved_goes_straight_back_to_the_start_panel()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            tab.UnsavedTableEditsAnswerForTests = _ => throw new InvalidOperationException("Nothing unsaved - nothing to ask.");

            await tab.OpenTableAsync(EntryA(tab));

            Assert.True(await tab.CloseTableAsync());

            Assert.False(tab.IsTableOpen);
            Assert.True(tab.GetControl<StackPanel>("StartPanel").IsVisible);
            Assert.False(tab.GetControl<BoardTableEditor>("TableEditor").IsVisible);
        });
    }

    // ###########################################################################################
    // *** CLOSING SAVES WHAT STILL WAITS, AND ASKS NOTHING (CRT 4.0 step 1, 2026-10-25). *** The
    // table saves itself a second after a change; a change made just before Close is saved by it.
    // ###########################################################################################
    [Fact]
    public async Task Closing_a_table_saves_what_still_waits_and_asks_nothing()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);

            tab.UnsavedTableEditsAnswerForTests = _ => throw new InvalidOperationException("Saved - nothing to ask.");

            Assert.True(await tab.CloseTableAsync());

            Assert.False(tab.IsTableOpen);
            Assert.Equal("Typed in the table", FirstFriendlyNameOnDisk(TabDraftsTests.TableBoardA));
        });
    }

    // ###########################################################################################
    // A save that cannot be made asks - and Cancel keeps the table and its change. Refused here: the
    // draft was written outside the table meanwhile ("Save to draft" in the Contribute tab, say), so
    // the question offers no Save (it was just tried) and says why - offering it made "Close table" a
    // loop (reported, 2026-09-24).
    // ###########################################################################################
    [Fact]
    public async Task A_save_that_is_refused_asks_and_Cancel_keeps_the_table_and_the_change()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);

            var asked = new List<UnsavedTableEditsPrompt>();
            tab.UnsavedTableEditsAnswerForTests = prompt =>
            {
                asked.Add(prompt);
                return UnsavedTableEditsChoice.Cancel;
            };

            WriteDraftWithChanges(TabDraftsTests.TableBoardA, rowCount: 3);

            Assert.False(await tab.CloseTableAsync());

            Assert.Equal([UnsavedTableEditsPrompt.DraftChangedOnDisk], asked);
            Assert.True(tab.IsTableOpen);
            Assert.True(tab.HasUnsavedTableEdits);
        });
    }

    // Discard closes on the draft as it was written elsewhere - that version is not touched.
    [Fact]
    public async Task A_save_that_is_refused_asks_and_Discard_closes_on_the_draft_as_saved()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);

            var asked = new List<UnsavedTableEditsPrompt>();
            tab.UnsavedTableEditsAnswerForTests = prompt =>
            {
                asked.Add(prompt);
                return UnsavedTableEditsChoice.Discard;
            };

            WriteDraftWithChanges(TabDraftsTests.TableBoardA, rowCount: 3);
            string written = FirstFriendlyNameOnDisk(TabDraftsTests.TableBoardA);

            Assert.True(await tab.CloseTableAsync());

            Assert.Equal([UnsavedTableEditsPrompt.DraftChangedOnDisk], asked);
            Assert.False(tab.IsTableOpen);
            Assert.Equal(written, FirstFriendlyNameOnDisk(TabDraftsTests.TableBoardA));
            Assert.NotEqual("Typed in the table", written);
        });
    }

    // A save that fails - another program holds the draft's file - asks too, with the reason.
    [Fact]
    public async Task Closing_while_another_program_holds_the_draft_asks_WITHOUT_Save()
    {
        Assert.SkipUnless(OperatingSystem.IsWindows(), "File sharing is advisory outside Windows.");

        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);

            var asked = new List<UnsavedTableEditsPrompt>();
            tab.UnsavedTableEditsAnswerForTests = prompt =>
            {
                asked.Add(prompt);
                return UnsavedTableEditsChoice.Cancel;
            };

            string workbook = DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA);

            using (new FileStream(workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                Assert.False(await tab.CloseTableAsync());
            }

            Assert.Equal([UnsavedTableEditsPrompt.DraftNotWritten], asked);
            Assert.True(tab.IsTableOpen);
        });
    }

    [Fact]
    public async Task Other_editors_are_told_about_unsaved_table_edits_only_for_the_same_board()
    {
        // The question the Contribute tab's "Save to draft" and the label editor ask before
        // writing a draft (2026-09-24): only unsaved edits in a table on THAT board stop them.
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();

            Assert.False(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardA));

            await tab.OpenTableAsync(EntryA(tab));
            Assert.False(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardA));

            MakeUnsavedEdit(tab);
            Assert.True(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardA));
            Assert.True(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardA.ToUpperInvariant()));
            Assert.False(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardB));
            Assert.False(tab.HasUnsavedTableEditsFor(null));

            Assert.Equal(DraftWorkbookEditOutcome.Saved, tab.TableEditor.SaveNow());
            Assert.False(tab.HasUnsavedTableEditsFor(TabDraftsTests.TableBoardA));
        });
    }

    // ###########################################################################################
    // *** ANOTHER EDITOR'S SAVE LANDS ON TOP OF WHAT THE TABLE HOLDS (CRT 4.0 step 1, 2026-10-25). ***
    // It used to be held back while the table had unsaved edits (the "SavingElsewhere" notice). Now
    // both change the one draft held in memory: the table hands over the change it has not pushed yet
    // (DraftSession.ChangeComing), the other editor's change lands on top, and one save writes both.
    // The table shows it at once, and its Ctrl+Z takes the other editor's change back first.
    // ###########################################################################################
    [Fact]
    public async Task Another_editors_save_lands_on_top_of_what_the_table_holds_and_the_tables_undo_takes_it_back()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));

            MakeUnsavedEdit(tab);

            DraftWorkbookEditOutcome outcome = await DraftEdits.ApplyAndSaveAsync(
                TabDraftsTests.TableBoardA,
                DraftStepWording.SchematicsAdded(1),
                board => board.WithSchematics([.. board.Schematics, new BoardSchematicEntry { SchematicName = "Front", SchematicImageFile = "top.png" }]));

            Assert.Equal(DraftWorkbookEditOutcome.Saved, outcome);

            // Both are in the file - the table's change was not lost under the other's save.
            Assert.Equal("Typed in the table", FirstFriendlyNameOnDisk(TabDraftsTests.TableBoardA));
            Assert.Contains(
                DraftWorkbookStore.LoadDraftBoard(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA)!.Schematics,
                schematic => schematic.SchematicName == "Front");

            // And on screen, at once.
            BoardTableSheet schematics = tab.TableEditor.DocumentForTests!.FindSheet(BoardWorkbookSchema.SheetBoardSchematics)!;
            Assert.Single(schematics.Rows);
            Assert.False(tab.HasUnsavedTableEdits);

            tab.TableEditor.Undo();

            DraftSession session = DraftManager.Sessions.Find(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA)!;
            Assert.Empty(session.Content.Board.Schematics);
            Assert.Equal("Typed in the table", session.Content.Board.Components[0].FriendlyName);
            Assert.Empty(tab.TableEditor.DocumentForTests!.FindSheet(BoardWorkbookSchema.SheetBoardSchematics)!.Rows);
        });
    }

    [Fact]
    public async Task When_the_table_reads_a_draft_written_elsewhere_the_drafts_row_count_follows_too()
    {
        // Reported: the table reloaded after Excel changed the draft, but the draft's row kept its
        // old "N rows changed". The Drafts tab refreshes when the table reads the draft again - after
        // another part of CRT wrote it - as it does on a save.
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));

            string before = tab.Drafts.Single(draft => draft.ExcelDataFile == TabDraftsTests.TableBoardA).RowSummary;

            WriteDraftWithChanges(TabDraftsTests.TableBoardA, rowCount: 5);
            tab.ReadTableDraftAgain();

            string after = tab.Drafts.Single(draft => draft.ExcelDataFile == TabDraftsTests.TableBoardA).RowSummary;
            Assert.NotEqual(before, after);
            Assert.Equal("5 rows changed", after);
            Assert.True(tab.IsTableOpen);
        });
    }

    // ###########################################################################################
    // *** THE DRAFT HELD IN MEMORY OUTLIVES ITS TABLE (DraftManager.Sessions, 2026-10-25). *** Opened
    // again, the table is on the same draft - a change made before is still one Ctrl+Z away - and a
    // file written meanwhile by another part of CRT is read first.
    // ###########################################################################################
    [Fact]
    public async Task A_table_opened_again_is_on_the_same_draft_and_reads_what_was_written_meanwhile()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);
            Assert.True(await tab.CloseTableAsync());

            await tab.OpenTableAsync(EntryA(tab));

            DraftSession session = tab.TableEditor.DraftSessionForTests!;
            Assert.Same(DraftManager.Sessions.Find(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA), session);
            Assert.True(session.CanUndo);
            Assert.Equal("Typed in the table", session.Content.Board.Components[0].FriendlyName);

            Assert.True(await tab.CloseTableAsync());
            WriteDraftWithChanges(TabDraftsTests.TableBoardA, rowCount: 4);
            await tab.OpenTableAsync(EntryA(tab));

            Assert.Same(session, tab.TableEditor.DraftSessionForTests);
            Assert.Equal(4, session.Content.Board.Components.Count);
        });
    }

    // ###########################################################################################
    // *** THE BOARD ON SCREEN CATCHES UP ONCE THE TABLE IS CLOSED (CRT 4.0 step 1, 2026-10-25). ***
    // A draft saves a second after every change; reading the whole board again each time would make
    // the table lag while typed into. The draft's row follows each save; the board, the table's close
    // (or leaving the tab).
    // ###########################################################################################
    [Fact]
    public async Task The_board_on_screen_is_read_again_when_the_table_closes_not_at_every_save()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var reloaded = new List<string>();
            tab.ReloadBoardOverrideForTests = reloaded.Add;

            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);
            Assert.Equal(DraftWorkbookEditOutcome.Saved, tab.TableEditor.SaveNow());

            Assert.Empty(reloaded);

            Assert.True(await tab.CloseTableAsync());

            Assert.Equal([TabDraftsTests.TableBoardA], reloaded);
        });
    }

    // ###########################################################################################
    // DISCARDING WITH THE TABLE OPEN STARTS NO READ OF THE FOLDER THAT IS GOING (code review,
    // 2026-11-02). The table had saved, so closing it caught the board on screen up - a load from the
    // draft folder started just before its delete, which does not wait: on Windows a file that load
    // held stopped the delete part-way, and "could not be deleted" blamed another program. Main reads
    // the board again once the folder is gone (RefreshHardwareAndBoardSelectionsAfterDraftChange).
    // ###########################################################################################
    [Fact]
    public async Task Discarding_with_the_table_open_starts_no_read_of_the_draft_that_is_going()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var reloaded = new List<string>();
            tab.ReloadBoardOverrideForTests = reloaded.Add;

            HardwareBoardEntry entry = EntryA(tab);

            await tab.OpenTableAsync(entry);
            MakeUnsavedEdit(tab);
            Assert.Equal(DraftWorkbookEditOutcome.Saved, tab.TableEditor.SaveNow());

            tab.DiscardConfirmed(entry);

            Assert.Empty(reloaded);
            Assert.False(tab.IsTableOpen);
            Assert.False(DraftBoardSource.HasDraft(DraftManager.DraftsRoot, TabDraftsTests.TableBoardA));

            // Nor later, for a draft that is no more.
            tab.CatchUpBoardOnScreen();
            Assert.Empty(reloaded);
        });
    }

    // ###########################################################################################
    // Another board's draft going says nothing of the board on screen (code review, 2026-11-03): what the
    // table saved was still to be read, and with this forgotten nothing asked for it until the next load.
    // ###########################################################################################
    [Fact]
    public async Task Discarding_another_boards_draft_leaves_the_board_on_screen_to_catch_up()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            var reloaded = new List<string>();
            tab.ReloadBoardOverrideForTests = reloaded.Add;

            await tab.OpenTableAsync(EntryA(tab));
            MakeUnsavedEdit(tab);
            Assert.Equal(DraftWorkbookEditOutcome.Saved, tab.TableEditor.SaveNow());

            tab.DiscardConfirmed(tab.HardwareBoardsOverrideForTests!.First(entry => entry.ExcelDataFile == TabDraftsTests.TableBoardB));

            Assert.True(tab.IsTableOpen);
            Assert.Empty(reloaded);

            tab.CatchUpBoardOnScreen();

            Assert.Equal([TabDraftsTests.TableBoardA], reloaded);
        });
    }

    [Fact]
    public async Task A_table_whose_draft_disappears_closes_on_the_next_refresh()
    {
        await UiTest.RunAsync(async () =>
        {
            TabDrafts tab = TabWithTwoDrafts();
            await tab.OpenTableAsync(EntryA(tab));

            // Discarded from elsewhere (or retired after publishing).
            DraftManager.DiscardDraft(TabDraftsTests.TableBoardA);
            tab.RefreshDrafts();

            Assert.False(tab.IsTableOpen);
            Assert.False(tab.GetControl<BoardTableEditor>("TableEditor").HasTable);
            Assert.Equal(TabDraftsTests.TableBoardB, Assert.Single(tab.Drafts).ExcelDataFile);
            Assert.Null(HeaderRow(tab));
        });
    }

    // ###########################################################################################
    // *** A DISCARD THAT CANNOT FINISH SAYS SO (code review, 2026-09-25). ***
    //
    // The delete used to throw straight out of a fire-and-forget command when a file in the draft
    // was locked - on Windows, its workbook open in Excel - leaving a half-deleted folder, a list
    // that never refreshed and no word to the contributor. It now reports the failure on the tab,
    // worded for the likely cause, and still refreshes the list.
    // ###########################################################################################
    [Fact]
    public void A_discard_blocked_by_a_LOCKED_file_is_reported_on_the_tab()
    {
        Assert.SkipUnless(OperatingSystem.IsWindows(), "File locks are only mandatory on Windows.");

        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            HardwareBoardEntry entry = BoardEntry("Commodore 64", "250407", excelDataFile);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry> { entry };
            tab.RefreshDrafts();

            string workbook = DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, excelDataFile);

            using (new FileStream(workbook, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                tab.DiscardConfirmed(entry);
            }

            string? message = tab.DiscardFailureTextForTests;

            Assert.NotNull(message);
            Assert.Contains(entry.ToString(), message);

            // Worded for the likely cause - a file open in another program. A CRT 4.0 draft is a
            // board file no spreadsheet program edits, so Excel is no longer named (2026-10-25).
            Assert.Contains("open in another program", message);
            Assert.DoesNotContain("Excel", message);
        });
    }

    [Fact]
    public void A_discard_that_succeeds_shows_no_failure_and_empties_the_list()
    {
        UiTest.Run(() =>
        {
            string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            HardwareBoardEntry entry = BoardEntry("Commodore 64", "250407", excelDataFile);

            var tab = new TabDrafts();
            tab.HardwareBoardsOverrideForTests = new List<HardwareBoardEntry> { entry };
            tab.RefreshDrafts();
            Assert.Single(tab.Drafts);

            tab.DiscardConfirmed(entry);

            Assert.Null(tab.DiscardFailureTextForTests);
            Assert.Empty(tab.Drafts);
        });
    }

    // ###########################################################################################
    // *** THE SUBMISSION BADGE (owner request, 2026-09-27): "When I have submitted my submission to
    // the server, then I need to see that somehow". *** A drafted board's row carries its latest
    // submission's state, in the words and colour "My submissions" gives that state - read here off
    // the RENDERED row, not only the model, since a badge that exists but is not drawn helps nobody.
    // ###########################################################################################
    private static SubmissionReceipt SentReceipt(long id, string boardId, string state, string sentUtc = "2026-09-27T10:46:11Z") => new()
    {
        SubmissionId = id,
        BoardId = boardId,
        LastKnownState = state,
        SentUtc = DateTimeOffset.Parse(sentUtc, System.Globalization.CultureInfo.InvariantCulture),
    };

    private static Border RenderedBadge(Window window) =>
        window.GetVisualDescendants().OfType<Border>().Single(border => border.Classes.Contains("SubmissionBadge"));

    // ###########################################################################################
    // Case 1 (owner request, 2026-10-03: "When a contributor has just submitted, then the "Submit"
    // button should be disabled, as the submitted is identical to what is in draft now"; cases
    // agreed with the project owner). The receipt carries the draft's fingerprint at sending; the
    // draft still gives it, so Submit is greyed out - and the reason shows on the greyed-out
    // button, which a disabled Avalonia button does not do unless it is told to.
    // ###########################################################################################
    [Fact]
    public void A_draft_just_sent_as_it_is_has_its_Submit_greyed_out_and_says_why()
    {
        UiTest.Run(() =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            string fingerprint = DraftFingerprint.Compute(
                DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, excelDataFile),
                DraftFolderLayout.GetBoardFolder(DraftManager.DraftsRoot, excelDataFile));

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests =
                [
                    SentReceipt(8, "Commodore/C64/250407", "pending", "2026-10-03T10:00:00Z") with { DraftFingerprint = fingerprint }
                ],
            };

            tab.RefreshDrafts();

            DraftListItem row = Assert.Single(tab.Drafts);
            Assert.False(row.CanSubmit);
            Assert.Equal(
                "You have already sent this draft as it is now, on 2026-October-3. Change something to send it again.",
                row.SubmitTooltip);

            tab.ShowBoard(tab.HardwareBoardsOverrideForTests![0], new BoardData(), "PAL", null);
            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Button submit = window.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, "Submit"));
            Assert.False(submit.IsEnabled);
            Assert.True(ToolTip.GetShowOnDisabled(submit));

            window.Close();
        });
    }

    // ###########################################################################################
    // *** ONE SUBMIT AT A TIME (code review, 2026-12-07). *** Submit stays pressable while the draft is checked off the UI
    // thread, so a double-click opened two Submit dialogs for one draft. The first press held in its check, the second
    // changes nothing: one check, then one dialog.
    // ###########################################################################################
    [Fact]
    public async Task A_second_Submit_while_one_is_under_way_opens_nothing()
    {
        await UiTest.RunAsync(async () =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests = [],
            };

            int dialogsOpened = 0;
            tab.SubmitWindowFactoryForTests = () =>
            {
                dialogsOpened++;
                return new SubmitDraftWindow();
            };

            var held = new TaskCompletionSource();
            tab.HoldErrorCheckForTests = held.Task;

            tab.RefreshDrafts();
            DraftListItem row = Assert.Single(tab.Drafts);

            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                row.SubmitCommand.Execute(null);
                Dispatcher.UIThread.RunJobs();
                row.SubmitCommand.Execute(null);
                Dispatcher.UIThread.RunJobs();

                held.SetResult();

                for (int attempt = 0; attempt < 200 && dialogsOpened == 0; attempt++)
                {
                    Dispatcher.UIThread.RunJobs();
                    await Task.Delay(10);
                }

                for (int attempt = 0; attempt < 30; attempt++)
                {
                    Dispatcher.UIThread.RunJobs();
                    await Task.Delay(10);
                }

                Assert.Equal(1, dialogsOpened);
            }
            finally
            {
                foreach (SubmitDraftWindow dialog in window.OwnedWindows.OfType<SubmitDraftWindow>().ToList())
                {
                    dialog.Close();
                }

                Dispatcher.UIThread.RunJobs();
                window.Close();
            }
        });
    }

    // ###########################################################################################
    // *** THE ROW CAN BE A MOMENT BEHIND, SO SUBMIT LOOKS AGAIN (code review, 2026-10-13: the check
    // was load-bearing and untested). *** The row was built before the receipt existed - Submit is
    // on - and by the time it is pressed the draft holds exactly what was sent. No dialog opens.
    // ###########################################################################################
    [Fact]
    public async Task Submit_looks_again_and_does_not_send_a_draft_already_sent_as_it_is()
    {
        await UiTest.RunAsync(async () =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests = [],
            };

            int dialogsOpened = 0;
            tab.SubmitWindowFactoryForTests = () =>
            {
                dialogsOpened++;
                return new SubmitDraftWindow();
            };

            tab.RefreshDrafts();
            DraftListItem row = Assert.Single(tab.Drafts);
            Assert.True(row.CanSubmit);

            string fingerprint = DraftFingerprint.Compute(
                DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, excelDataFile),
                DraftFolderLayout.GetBoardFolder(DraftManager.DraftsRoot, excelDataFile));

            // Sent meanwhile (from the row the contributor had not refreshed).
            tab.ReceiptsOverrideForTests =
            [
                SentReceipt(8, "Commodore/C64/250407", "pending", "2026-10-03T10:00:00Z") with { DraftFingerprint = fingerprint }
            ];

            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            row.SubmitCommand.Execute(null);

            for (int attempt = 0; attempt < 50; attempt++)
            {
                Dispatcher.UIThread.RunJobs();
                await Task.Delay(10);
            }

            Assert.Equal(0, dialogsOpened);
            Assert.False(Assert.Single(tab.Drafts).CanSubmit);

            window.Close();
        });
    }

    [Fact]
    public void A_submitted_draft_shows_its_submissions_state_as_a_badge_beside_its_name()
    {
        UiTest.Run(() =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests = [SentReceipt(8, "Commodore/C64/250407", "pending")],
            };

            tab.RefreshDrafts();

            DraftListItem row = Assert.Single(tab.Drafts);
            Assert.True(row.HasSubmission);
            Assert.Equal("Submitted - awaiting feedback from a maintainer", row.SubmissionStateText);
            Assert.Contains("2026-September-27", row.SubmissionTooltip, StringComparison.Ordinal);

            tab.ShowBoard(tab.HardwareBoardsOverrideForTests![0], new BoardData(), "PAL", null);
            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Border badge = RenderedBadge(window);
            Assert.True(badge.IsEffectivelyVisible);
            Assert.Equal("Submitted - awaiting feedback from a maintainer", badge.GetVisualDescendants().OfType<TextBlock>().Single().Text);

            window.Close();
        });
    }

    [Fact]
    public void A_draft_never_submitted_has_no_badge()
    {
        UiTest.Run(() =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests = [SentReceipt(3, "Commodore/C64/250466", "pending")],
            };

            tab.RefreshDrafts();
            Assert.False(Assert.Single(tab.Drafts).HasSubmission);

            tab.ShowBoard(tab.HardwareBoardsOverrideForTests![0], new BoardData(), "PAL", null);
            var window = new Window { Content = tab, Width = 1300, Height = 600 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Assert.False(RenderedBadge(window).IsEffectivelyVisible);

            window.Close();
        });
    }

    // The badge moves with the review: the NEWEST submission's state, not the first one's.
    [Fact]
    public void The_badge_follows_the_newest_submission_of_the_board()
    {
        UiTest.Run(() =>
        {
            const string excelDataFile = "Commodore/C128/310378 Open128/Data C128 310378 Open128 v2.0.0.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 128", "310378 Open128", excelDataFile)],
                ReceiptsOverrideForTests =
                [
                    SentReceipt(5, "Commodore/C128/310378 Open128", "withdrawn", "2026-09-20T10:00:00Z"),
                    SentReceipt(8, "Commodore/C128/310378 Open128", "merged", "2026-09-27T10:46:11Z"),
                ],
            };

            tab.RefreshDrafts();

            Assert.Equal("Published to the BETA source", Assert.Single(tab.Drafts).SubmissionStateText);
        });
    }

    // ###########################################################################################
    // The colour is "My submissions"' own for that state (SubmissionListItem.AccentFor), so the two
    // cannot disagree - "Changes requested" is the orange that says the contributor has something
    // to do, in both places.
    // ###########################################################################################
    [Theory]
    [InlineData("changes_requested", SubmissionOutcomeKind.NeedsAction)]
    [InlineData("merged", SubmissionOutcomeKind.Good)]
    [InlineData("rejected", SubmissionOutcomeKind.Bad)]
    [InlineData("pending", SubmissionOutcomeKind.Waiting)]
    public void The_badge_is_coloured_as_My_submissions_colours_the_same_state(string state, SubmissionOutcomeKind kind)
    {
        UiTest.Run(() =>
        {
            const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
            WriteDraftWithChanges(excelDataFile);

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                ReceiptsOverrideForTests = [SentReceipt(8, "Commodore/C64/250407", state)],
            };

            tab.RefreshDrafts();

            var expected = (Avalonia.Media.ISolidColorBrush)SubmissionListItem.AccentFor(kind);
            var actual = (Avalonia.Media.ISolidColorBrush)Assert.Single(tab.Drafts).SubmissionAccentBrush!;

            Assert.Equal(expected.Color, actual.Color);
        });
    }

    // ###########################################################################################
    // *** STRAIGHT AFTER A SUCCESSFUL SEND THE BADGE SAYS IT WAS SUBMITTED (owner report,
    // 2026-09-27). *** It read "Not checked yet": the receipt is recorded before the upload with no
    // state, and nothing recorded the state the server confirmed at finalise. This drives the real
    // store the way SubmitDraftWindow does - Record, then RecordFinalised - and reads the badge.
    // ###########################################################################################
    [Fact]
    public void Straight_after_a_successful_send_the_badge_says_submitted_rather_than_not_checked_yet()
    {
        UiTest.Run(() =>
        {
            using var receipts = new TempWorkspace();
            SubmissionReceiptStore.LoadFrom(System.IO.Path.Combine(receipts.Root, "submissions.json"));

            try
            {
                const string excelDataFile = "Commodore/C64/250407/Data.xlsx";
                WriteDraftWithChanges(excelDataFile);

                SubmissionReceiptStore.Record(new SubmissionReceipt
                {
                    SubmissionId = 9,
                    UploadToken = "tok",
                    BoardId = "Commodore/C64/250407",
                    SentUtc = DateTimeOffset.UtcNow,
                });

                SubmissionReceiptStore.RecordFinalised(
                    new SubmissionResult { SubmissionId = 9, IsAccepted = true, State = "pending" }, DateTimeOffset.UtcNow);

                var tab = new TabDrafts
                {
                    HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", excelDataFile)],
                };

                tab.RefreshDrafts();

                Assert.Equal("Submitted - awaiting feedback from a maintainer", Assert.Single(tab.Drafts).SubmissionStateText);
            }
            finally
            {
                SubmissionReceiptStore.LoadFrom(string.Empty);
            }
        });
    }

    // ###########################################################################################
    // *** DISCARDING A DRAFT WHOSE SUBMISSION IS STILL WITH THE MAINTAINERS TELLS THEM (owner
    // request, 2026-09-28). *** The receipt is marked first (so no network still gets it reported at
    // the next launch), the notice is sent with the submission's own token, and a 204 finishes it.
    // A submission already published is not reported - nobody can act on it any more.
    // ###########################################################################################
    [Fact]
    public async Task Discarding_a_draft_with_a_submission_in_BETA_tells_the_server_once()
    {
        await UiTest.RunAsync(async () =>
        {
            using var receipts = new TempWorkspace();
            SubmissionReceiptStore.LoadFrom(System.IO.Path.Combine(receipts.Root, "submissions.json"));

            try
            {
                const string excelDataFile = "Commodore/C128/310378/Data.xlsx";
                WriteDraftWithChanges(excelDataFile);

                SubmissionReceiptStore.Record(new SubmissionReceipt { SubmissionId = 9, UploadToken = "tok9", BoardId = "Commodore/C128/310378", SentUtc = DateTimeOffset.UtcNow, LastKnownState = "merged" });
                SubmissionReceiptStore.Record(new SubmissionReceipt { SubmissionId = 8, UploadToken = "tok8", BoardId = "Commodore/C128/310378", SentUtc = DateTimeOffset.UtcNow, LastKnownState = "published" });

                HardwareBoardEntry entry = BoardEntry("Commodore 128", "310378", excelDataFile);
                var sent = new List<(long Id, string Token)>();

                var tab = new TabDrafts
                {
                    HardwareBoardsOverrideForTests = [entry],
                    DraftDiscardSendOverrideForTests = (id, token, _) =>
                    {
                        sent.Add((id, token));
                        return Task.FromResult<int?>(204);
                    }
                };

                tab.RefreshDrafts();

                IReadOnlyList<SubmissionReceipt> unfinished = DraftDiscardContract.WhichToReport(SubmissionReceiptStore.All, "Commodore/C128/310378");
                tab.DiscardConfirmed(entry, unfinished);

                // The report sent in the background, to its end - the receipt marked reported after the send answered too.
                Assert.NotNull(tab.DiscardReportForTests);
                await UiTest.EndedAsync(tab.DiscardReportForTests, "The discard's report");

                Assert.Equal([(9L, "tok9")], sent);

                SubmissionReceipt told = SubmissionReceiptStore.All.Single(receipt => receipt.SubmissionId == 9);
                Assert.NotNull(told.DraftDiscardedUtc);
                Assert.True(told.DraftDiscardReported);
                Assert.Null(SubmissionReceiptStore.All.Single(receipt => receipt.SubmissionId == 8).DraftDiscardedUtc);
            }
            finally
            {
                SubmissionReceiptStore.LoadFrom(string.Empty);
            }
        });
    }

    // ###########################################################################################
    // *** A DISCARD THAT STOPPED PART-WAY TELLS NOBODY (code review, 2026-10-13). *** With the
    // workbook open in Excel the delete stops and the tab says "press Discard again" - but the
    // maintainers were already told the draft was discarded, and a second Discard reported nothing
    // (the receipt was marked). If the contributor then kept the draft, the queue showed a discard
    // that never happened. Only a discard that finished is reported.
    // ###########################################################################################
    [Fact]
    public void A_discard_that_did_not_finish_is_not_reported()
    {
        UiTest.Run(() =>
        {
            using var receipts = new TempWorkspace();
            SubmissionReceiptStore.LoadFrom(System.IO.Path.Combine(receipts.Root, "submissions.json"));

            try
            {
                const string excelDataFile = "Commodore/C128/310378/Data.xlsx";
                WriteDraftWithChanges(excelDataFile);

                SubmissionReceiptStore.Record(new SubmissionReceipt { SubmissionId = 9, UploadToken = "tok9", BoardId = "Commodore/C128/310378", SentUtc = DateTimeOffset.UtcNow, LastKnownState = "merged" });

                HardwareBoardEntry entry = BoardEntry("Commodore 128", "310378", excelDataFile);
                var sent = new List<long>();

                var tab = new TabDrafts
                {
                    HardwareBoardsOverrideForTests = [entry],
                    DiscardOverrideForTests = _ => false,
                    DraftDiscardSendOverrideForTests = (id, _, _) =>
                    {
                        sent.Add(id);
                        return Task.FromResult<int?>(204);
                    }
                };

                tab.RefreshDrafts();

                tab.DiscardConfirmed(entry, DraftDiscardContract.WhichToReport(SubmissionReceiptStore.All, "Commodore/C128/310378"));

                // No report was started at all - not merely none sent within a pause.
                Assert.Null(tab.DiscardReportForTests);
                Assert.Empty(sent);
                Assert.Null(SubmissionReceiptStore.All.Single(receipt => receipt.SubmissionId == 9).DraftDiscardedUtc);
            }
            finally
            {
                SubmissionReceiptStore.LoadFrom(string.Empty);
            }
        });
    }

    // ###########################################################################################
    // *** A CLICK SURVIVES THE LIST BEING READ AGAIN (owner report, 2026-10-10: "I do need to click
    // it twice before it does react"). *** CRT's window coming to the front reads the list again
    // (TabDrafts.OutsideChanges.cs) - and a click INTO the window is what brings it to the front,
    // so that read ran between the press and the release. It rebuilt every row: the pressed button
    // was thrown away, and the release landed on a new one that had never seen the press. A read
    // that finds nothing changed must keep the rows, and so the buttons on them.
    // ###########################################################################################
    // Since CRT 4.0 step 2 the row is the draft's header, and the board's parts are on the left -
    // the header's buttons and the left column's must both survive the read.
    [Theory]
    [InlineData("Review changes")]
    [InlineData("Discard draft")]
    [InlineData("Add component")]
    public void A_click_on_a_rows_button_survives_the_list_being_read_again_mid_click(string label)
    {
        string excelDataFile = "Commodore/C64/250407/Data.xlsx";
        WriteDraftWithChanges(excelDataFile);

        UiTest.Run(() =>
        {
            HardwareBoardEntry entry = BoardEntry("Commodore 64", "250407", excelDataFile);
            var tab = new TabDrafts { HardwareBoardsOverrideForTests = [entry] };
            tab.RefreshDrafts();
            tab.ShowBoard(entry, new BoardData(), "PAL", null);

            // Tall enough for "Add component" under the left column's entries - a button below the
            // window takes no press.
            var window = new Window { Content = tab, Width = 1300, Height = 720 };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                Button button = tab.GetVisualDescendants().OfType<Button>().Single(candidate => (candidate.Content as string) == label);

                // The window the button opens is not what is tested here - only that the click lands.
                int clicks = 0;
                button.Command = null;
                button.Click += (_, _) => clicks++;

                Point centre = button.TranslatePoint(new Point(button.Bounds.Width / 2, button.Bounds.Height / 2), window)!.Value;

                window.MouseDown(centre, Avalonia.Input.MouseButton.Left);
                tab.RefreshDrafts();
                Dispatcher.UIThread.RunJobs();
                window.MouseUp(centre, Avalonia.Input.MouseButton.Left);
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(1, clicks);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // ###########################################################################################
    // *** THE BOARD ON SCREEN IS READ AGAIN ONLY WHEN "Schematic images" OR "KiCad data" CHANGED
    // THE DRAFT (owner report, 2026-10-10: closing the window refreshed the detached schematic
    // thumbnails although nothing had changed). ***
    // ###########################################################################################
    [Fact]
    public void Closing_the_board_files_window_reloads_the_board_only_after_a_change()
    {
        string excelDataFile = "Commodore/C64/250407/Data.xlsx";
        WriteDraftWithChanges(excelDataFile);

        UiTest.Run(() =>
        {
            HardwareBoardEntry entry = BoardEntry("Commodore 64", "250407", excelDataFile);
            var reloaded = new List<string>();

            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [entry],
                ReloadBoardOverrideForTests = reloaded.Add,
            };

            tab.RefreshDrafts();

            tab.CatchUpAfterBoardFiles(entry, changedTheDraft: false);
            Assert.Empty(reloaded);

            tab.CatchUpAfterBoardFiles(entry, changedTheDraft: true);
            Assert.Equal([excelDataFile], reloaded);
        });
    }

    // Nothing changed: the same row objects stay. Something changed: only that row is replaced.
    [Fact]
    public void Reading_the_list_again_keeps_every_row_whose_content_did_not_change()
    {
        string first = "Commodore/C64/250407/Data.xlsx";
        string second = "Commodore/C64/250469/Data.xlsx";
        WriteDraftWithChanges(first, rowCount: 1);
        WriteDraftWithChanges(second, rowCount: 2);

        UiTest.Run(() =>
        {
            var tab = new TabDrafts
            {
                HardwareBoardsOverrideForTests = [BoardEntry("Commodore 64", "250407", first), BoardEntry("Commodore 64", "250469", second)]
            };

            tab.RefreshDrafts();
            List<DraftListItem> before = tab.Drafts.ToList();

            tab.RefreshDrafts();
            Assert.Equal(before, tab.Drafts);

            // The second draft gains a row in Excel, say - only its own row is new.
            WriteDraftWithChanges(second, rowCount: 3);
            tab.RefreshDrafts();

            Assert.Equal(2, tab.Drafts.Count);
            Assert.Same(before[0], tab.Drafts[0]);
            Assert.NotSame(before[1], tab.Drafts[1]);
            Assert.Equal("3 rows changed", tab.Drafts[1].RowSummary);
        });
    }
}
