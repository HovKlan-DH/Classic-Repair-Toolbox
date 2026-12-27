using System;
using System.Collections.Generic;
using System.IO;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// When a local draft has done its job and can be deleted without asking (owner request,
// 2026-09-23).
//
// *** THIS DECIDES WHETHER TO DESTROY A FOLDER, WITH NO CONFIRMATION, so every test here is
// really asking one question: can this rule ever delete work that exists nowhere else? ***
// TabDrafts' manual Discard button confirms first precisely because it can; this path is only
// allowed to run when the draft has been PROVED redundant, so the bytes it removes are a
// duplicate of data the sync can hand back.
//
// The gap it fills: TabDrafts' own header said a draft "goes away when the work is actually
// published and the synced data starts carrying it", and nothing ever implemented that sentence.
// DraftManager.DiscardDraft had exactly one caller - the button.
//
// Shares the "BoardData" collection because BoardDataReader caches loaded boards in a static
// dictionary keyed by path, and these tests write and read workbooks.
// ###########################################################################################
[Collection("BoardData")]
public sealed class DraftRetirementTests : IDisposable
{
    // ###########################################################################################
    // The folder stamp says whether every write in the folder has settled (StampSettling), so a
    // cache keyed by it trusts it only then (code review, 2026-10-13) - and it is the same stamp
    // either way.
    // ###########################################################################################
    [Fact]
    public void A_folder_stamp_is_settled_only_once_every_write_in_it_is_old_enough()
    {
        using var workspace = new TempWorkspace();
        string folder = Path.Combine(workspace.Root, "Draft");
        Directory.CreateDirectory(Path.Combine(folder, "Images"));

        string old = Path.Combine(folder, "a.txt");
        string fresh = Path.Combine(folder, "Images", "b.png");
        File.WriteAllText(old, "a");
        File.WriteAllText(fresh, "b");
        File.SetLastWriteTimeUtc(old, DateTime.UtcNow.AddMinutes(-5));

        string first = DraftRetirement.FolderStamp(folder, out bool freshSettled);
        Assert.False(freshSettled);

        File.SetLastWriteTimeUtc(fresh, DateTime.UtcNow.AddMinutes(-5));

        string second = DraftRetirement.FolderStamp(folder, out bool oldSettled);
        Assert.True(oldSettled);

        // A write time is part of the stamp.
        Assert.NotEqual(first, second);
        Assert.Equal(second, DraftRetirement.FolderStamp(folder));
    }

    // ###########################################################################################
    // *** "returned" IS NOT PUBLISHED (code review, 2026-09-27). *** It was merged and has been
    // taken back OUT of BETA, so its work is no longer in the published tree - and the draft may
    // be the only copy the contributor has to correct it from. Retiring it would delete exactly
    // the thing the rollback's mail tells them to use.
    // ###########################################################################################
    [Fact]
    public void A_submission_taken_back_out_of_BETA_does_not_retire_its_draft()
    {
        Assert.False(DraftRetirement.IsPublishedState("returned"));
        Assert.False(DraftRetirement.IsPublishedState("Returned"));
    }

    private readonly TempWorkspace thisWorkspace = new();

    private string DraftsRoot => Path.Combine(this.thisWorkspace.Root, "Drafts");

    private string DataRoot => Path.Combine(this.thisWorkspace.Root, "Data");

    private const string BoardKey = "Commodore/C64/250407/Data C64 250407.xlsx";

    // What a real SubmissionReceipt carries: the board's id, built from the workbook path when it
    // was submitted - never the workbook path itself. Receipts here used to carry BoardKey, which
    // no real receipt ever does, and that is how the app's lookup by id finding nothing went unseen.
    private static readonly string BoardId = BoardDescriptorRules.BoardIdFromExcelDataFile(DraftRetirementTests.BoardKey);

    public void Dispose() => this.thisWorkspace.Dispose();

    // ------------------------------------------------------------------ IsPublishedState

    [Theory]
    [InlineData("published")]
    [InlineData("PUBLISHED")]
    [InlineData("  published  ")]
    public void A_state_meaning_it_is_in_the_PRODUCTION_data_counts(string state)
    {
        Assert.True(DraftRetirement.IsPublishedState(state));
    }

    // ###########################################################################################
    // *** BETA DOES NOT COUNT (owner decision, 2026-09-27). *** "merged" is in the BETA data only,
    // and a maintainer can still push it back to the queue - after which a draft retired at the
    // BETA stage was simply gone from the contributor's machine. It used to count; it must not.
    // ###########################################################################################
    [Theory]
    [InlineData("merged")]
    [InlineData("  MERGED  ")]
    [InlineData("returned")]
    public void A_submission_only_in_BETA_does_not_count(string state)
    {
        Assert.False(DraftRetirement.IsPublishedState(state));
    }

    // ###########################################################################################
    // *** "approved" AND "accepted" MUST NOT COUNT, and this is the test that keeps it that way. ***
    //
    // Both are past the maintainer's decision and both render as a cheerful green row, so treating
    // them as "published" is an easy and very damaging mistake: an approved submission has NOT
    // been written to the data tree yet. Retiring the draft at that point deletes the work before
    // anything carries it, and the next sync brings down a board that still lacks the change.
    // ###########################################################################################
    [Theory]
    [InlineData("approved")]
    [InlineData("accepted")]
    [InlineData("pending")]
    [InlineData("changes_requested")]
    [InlineData("rejected")]
    [InlineData("withdrawn")]
    [InlineData("")]
    [InlineData(null)]
    public void A_state_that_is_NOT_yet_in_the_published_tree_does_not_count(string? state)
    {
        Assert.False(DraftRetirement.IsPublishedState(state));
    }

    // ------------------------------------------------------------------ IsRetirable

    [Fact]
    public void A_draft_IDENTICAL_to_the_published_board_is_retirable()
    {
        // The whole point: the contributor's change has shipped, the sync has brought it back
        // down, and the draft now says nothing the published board does not.
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** THE TEST THAT STOPS THIS BEING A DATA-LOSS BUG. ***
    //
    // The contributor kept working after submitting, so the draft holds an edit nobody has
    // published. A rule that trusted the server's "published" state alone would delete it.
    // ###########################################################################################
    [Fact]
    public void A_draft_STILL_DIFFERING_from_the_published_board_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU, second revision"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** ROWS IN ANOTHER ORDER ARE WORK (owner decision, 2026-10-30). *** Every row as published, but
    // the contributor moved them - an order stable does not have yet is not "reached stable", and the
    // draft holding it is the only copy of it.
    // ###########################################################################################
    [Fact]
    public void A_draft_holding_its_rows_in_another_order_is_NOT_retirable()
    {
        BoardData published = DraftRetirementTests.BoardWith("CPU");
        published.Components.Add(new ComponentEntry { BoardLabel = "U9", Description = "VIC" });

        BoardData draft = DraftRetirementTests.BoardWith("CPU");
        draft.Components.Insert(0, new ComponentEntry { BoardLabel = "U9", Description = "VIC" });

        this.WritePublished(published);
        this.WriteDraft(draft);

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** THE SECOND RECTANGLE OF A COMPONENT IS WORK (code review, 2026-11-02). *** Compared on schematic
    // + label, first wins, a draft that moved it read as identical to the published board and was deleted
    // here, the rectangle with it. Their order alone is no work, and that draft goes.
    // ###########################################################################################
    private static BoardData BoardMarked(params string[] xs)
    {
        BoardData board = DraftRetirementTests.BoardWith("CPU");
        board.Schematics.Add(new BoardSchematicEntry { SchematicName = "Sheet 1" });
        board.ComponentHighlights.AddRange(xs.Select(x =>
            new ComponentHighlightEntry { SchematicName = "Sheet 1", BoardLabel = "U8", X = x, Y = "2", Width = "3", Height = "4" }));
        return board;
    }

    [Fact]
    public void A_draft_that_moved_a_second_rectangle_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardMarked("1", "10"));
        this.WriteDraft(DraftRetirementTests.BoardMarked("1", "20"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_that_added_a_third_rectangle_or_deleted_a_second_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardMarked("1", "10"));

        this.WriteDraft(DraftRetirementTests.BoardMarked("1", "10", "20"));
        Assert.False(DraftRetirement.IsRetirable(this.Status()));

        this.WriteDraft(DraftRetirementTests.BoardMarked("1"));
        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_holding_the_same_rectangles_in_another_order_is_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardMarked("1", "10"));
        this.WriteDraft(DraftRetirementTests.BoardMarked("10", "1"));

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_with_an_EXTRA_row_is_NOT_retirable()
    {
        // Equality has to mean every row, not just the ones that happen to pair up. An added
        // component is work that exists only in the draft.
        BoardData published = DraftRetirementTests.BoardWith("CPU");

        BoardData draft = DraftRetirementTests.BoardWith("CPU");
        draft.Components.Add(new ComponentEntry { BoardLabel = "U9", Description = "VIC" });

        this.WritePublished(published);
        this.WriteDraft(draft);

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** A BOARD THAT EXISTS ONLY AS A DRAFT IS NOT RETIRED WHILE NOTHING IS PUBLISHED. ***
    //
    // There is no published board to compare against, so "no differences" would be vacuously true
    // against nothing at all - and the folder being deleted would be the only copy of a brand-new
    // board the contributor built from scratch. Since 2026-09-25 a new board's draft IS retired
    // once its published board is here (below); this is the half that must still hold.
    // ###########################################################################################
    [Fact]
    public void A_DRAFT_ONLY_board_is_not_retirable_while_nothing_is_published()
    {
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        DraftMarkerStore.Save(
            DraftFolderLayout.GetMarkerPath(this.DraftsRoot, DraftRetirementTests.BoardKey),
            new DraftMarker
            {
                BoardKey = DraftRetirementTests.BoardKey,
                BaseRevision = string.Empty,
                NewBoard = new NewBoardRegistration
                {
                    HardwareName = "C64",
                    BoardName = "250407",
                    ExcelDataFile = DraftRetirementTests.BoardKey,
                },
                CreatedUtc = "2026-09-23T00:00:00Z",
            });

        Assert.False(DraftRetirement.IsRetirable(
            DraftStatusReader.Resolve(this.DataRoot, this.DraftsRoot, DraftRetirementTests.BoardKey)));
    }

    [Fact]
    public void A_missing_PUBLISHED_workbook_is_NOT_retirable()
    {
        // The publish may be perfectly real and the sync simply not have run yet. Deleting here
        // would remove the draft before the data that replaces it has arrived.
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_missing_or_null_draft_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));

        // No draft workbook written, so Resolve finds no marker and answers null.
        Assert.False(DraftRetirement.IsRetirable(
            DraftStatusReader.Resolve(this.DataRoot, this.DraftsRoot, DraftRetirementTests.BoardKey)));

        Assert.False(DraftRetirement.IsRetirable(null));
    }

    [Fact]
    public void An_UNREADABLE_draft_workbook_is_NOT_retirable()
    {
        // Failing closed. A workbook that cannot be parsed might hold anything, and "I could not
        // read it" is not evidence that it is redundant.
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        File.WriteAllText(
            DraftFolderLayout.GetWorkbookPath(this.DraftsRoot, DraftRetirementTests.BoardKey),
            "this is not a workbook");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ------------------------------------------------------------------ Beyond the rows

    // ###########################################################################################
    // *** ROWS ARE NOT THE WHOLE DRAFT (code review, 2026-09-25). ***
    //
    // A draft folder also carries the KiCad calibrations (in the sidecar - BoardData has no
    // section for them) and the bytes of every file it references. IsRetirable used to compare
    // rows alone, so re-calibrating an overlay, or replacing a scan with a corrected one under
    // the same name, after submitting was deleted without asking once the published rows caught
    // up - the exact "kept working after submitting" case the class promises to protect.
    // ###########################################################################################
    [Fact]
    public void A_draft_with_a_DIFFERENT_KiCad_calibration_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWithSchematic("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWithSchematic("CPU"));

        this.WriteCalibration(this.PublishedWorkbook, offsetX: 10);
        this.WriteCalibration(this.DraftWorkbook, offsetX: 12);

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_with_a_calibration_the_published_board_LACKS_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWithSchematic("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWithSchematic("CPU"));

        this.WriteCalibration(this.DraftWorkbook, offsetX: 12);

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_whose_calibration_MATCHES_the_published_one_is_retirable()
    {
        // The anti-vacuity partner of the two above: a calibration that shipped must not keep the
        // draft alive for ever.
        this.WritePublished(DraftRetirementTests.BoardWithSchematic("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWithSchematic("CPU"));

        this.WriteCalibration(this.PublishedWorkbook, offsetX: 12);
        this.WriteCalibration(this.DraftWorkbook, offsetX: 12);

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** IN CRT 4.0 THE FILES ARE NAMED BY THE BOARD AND STORED BY CHECKSUM (2026-10-24). *** A
    // draft's own bytes are in its store ("Files/<ab>/<sha>"), and a file just picked lies in the
    // folder under its name until the next write takes it in. Each must be the published board's
    // for the draft to retire: stored bytes the tree's store holds, a file of a name the published
    // board lists with the same bytes.
    // ###########################################################################################
    [Fact]
    public void A_draft_file_REPLACED_under_the_same_name_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Sheet1.png", "the original scan");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.WriteFile(this.DraftFolder, "Sheet1.png", "a corrected scan");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_draft_file_the_published_board_does_NOT_have_is_NOT_retirable()
    {
        // A KiCad project imported and not yet published. The folder is not a duplicate of anything.
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.WriteFile(this.DraftFolder, Path.Combine("KiCad data", "board.kicad_pcb"), "traces");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // The contributor's new picture, stored in the draft - and now in the tree's store, because
    // the submission carrying it was published.
    [Fact]
    public void A_drafts_stored_file_that_is_now_published_is_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Component images/HotCPU.png", "the new image");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "Component images/HotCPU.png", "the new image"));

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_drafts_stored_file_that_is_not_published_yet_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "Component images/7408.jpg", "new"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // *** BYTES THE TREE'S STORE HOLDS ARE NOT THIS BOARD'S FILE (code review, 2026-11-02). *** The
    // store is shared by every board, so "the tree has these bytes" says nothing of this board: a KiCad
    // file imported after the last submission, or a file replaced under its name, with bytes ANOTHER
    // board lists had its rows and bytes all "match", and the draft was deleted though its list was not
    // this board's. Each file the draft lists must be the published board's, name and checksum.
    // ###########################################################################################
    [Fact]
    public void A_file_imported_with_bytes_only_another_board_lists_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        StoredFiles.Put(this.DataRoot, "KiCad data/other board.kicad_pcb", "traces");
        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "KiCad data/board.kicad_pcb", "traces"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    [Fact]
    public void A_file_replaced_under_its_name_with_bytes_another_board_lists_is_NOT_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Images/Sheet1.png", "the published scan");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        StoredFiles.Put(this.DataRoot, "Images/Other board.png", "a corrected scan");
        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "Images/Sheet1.png", "a corrected scan"));

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // The anti-vacuity partner: the same name and bytes as published, its checksum in other capitals.
    [Fact]
    public void A_file_the_draft_lists_as_the_published_board_does_is_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Images/Sheet1.png", "the published scan");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        BoardDocument.StoredFileRow listed = StoredFiles.EntryFor("Images/Sheet1.png", "the published scan");
        this.ListInDraft(new BoardDocument.StoredFileRow { Name = listed.Name, Sha256 = listed.Sha256.ToUpperInvariant(), Size = listed.Size });

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // A recording opted out of ("Download oscilloscope recordings") never reaches the tree's store, so the draft that sent it
    // does not wait for it: the published board lists its very checksum. Bytes that are not those keep the draft, and a picture
    // is waited for as ever.
    // ###########################################################################################
    [Theory]
    [InlineData("Scope baseline/U8_1.crtrec", "the recording", true)]
    [InlineData("Scope baseline/U8_1.crtrec", "other bytes under that name", false)]
    [InlineData("Scope baseline/U8_1.png", "the recording", false)]
    public void A_published_recording_that_is_not_on_this_computer_does_not_keep_the_draft(string name, string bytes, bool retired)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish(name, "the recording");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        BoardDocument.StoredFileRow listed = StoredFiles.Put(this.DraftFolder, name, "the recording");
        this.ListInDraft(listed);
        File.WriteAllText(StoredFiles.PathOf(this.DraftFolder, listed), bytes);
        File.Delete(StoredFiles.PathOf(this.DataRoot, listed));

        Assert.Equal(retired, DraftRetirement.IsRetirable(this.Status()));
    }

    // ###########################################################################################
    // Bytes the draft's board file no longer lists are no work of the contributor's (code review,
    // 2026-10-26): the draft held in memory keeps them in the store while its history could bring a
    // row back citing them, and the next run's first save tidies them - a run that ended without one
    // must not keep a published draft for ever.
    // ###########################################################################################
    [Fact]
    public void Stored_bytes_the_drafts_board_file_does_not_list_do_not_keep_it()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        StoredFiles.Put(this.DraftFolder, "Component images/7408.jpg", "a picture added and removed again");

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // Lists `file` in the draft's board file, as a write of the draft does once a row cites it.
    private void ListInDraft(BoardDocument.StoredFileRow file)
    {
        BoardFiles.Change(this.DraftWorkbook, document => document.Files.Add(file));
        BoardDataReader.ClearCache(this.DraftWorkbook);
    }

    [Fact]
    public void A_draft_whose_files_are_BYTE_IDENTICAL_to_the_published_ones_is_retirable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Images/Sheet1.png", "same bytes");
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.WriteFile(this.DraftFolder, Path.Combine("Images", "Sheet1.png"), "same bytes");

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // A converted draft keeps its Excel-era files in a folder of CRT's own - never the
    // contributor's work, and never a reason to keep the draft.
    [Fact]
    public void The_Excel_era_files_a_conversion_set_aside_do_not_keep_a_draft()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        this.WriteFile(this.DraftFolder, Path.Combine(DraftConversion.OriginalsFolder, "Data C64 250407.xlsx"), "the old workbook");
        this.WriteFile(this.DraftFolder, Path.Combine(DraftConversion.OriginalsFolder, "Issue 4.B.png"), "an old copy");

        Assert.True(DraftRetirement.IsRetirable(this.Status()));
    }

    // ------------------------------------------------------------------ A draft that lost its workbook

    // ###########################################################################################
    // *** A DISCARD THAT STOPPED PART-WAY LEFT A DRAFT WITH NO WORKBOOK (owner report, 2026-10-02;
    // cases agreed with the project owner). *** Retiring the ZX Spectrum Issue 4B draft deleted its
    // workbook and sidecar and then stopped at an image something had open, leaving the marker and
    // three images byte-identical to stable. With no workbook to compare, every later check refused
    // it, so it stayed - "0 rows changed", with the drift bar up - for good. The delete order is
    // fixed (DraftWorkbookStore.Discard); these are the rule that clears a draft ALREADY in that
    // state: retired when nothing left in its folder differs from the published board. (A 4.0
    // draft has no separate highlights file to leave behind - its board file holds them.)
    // ###########################################################################################

    // Case 1.
    [Fact]
    public void A_published_draft_that_lost_its_workbook_and_holds_only_files_identical_to_stable_is_retired()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Issue 4.B.png", "the published scan");

        this.WriteDraftThatLostItsWorkbook();
        this.WriteFile(this.DraftFolder, "Issue 4.B.png", "the published scan");
        StoredFiles.Put(this.DraftFolder, "Issue 4.B.png", "the published scan");

        RetirableDraft found = Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")],
            this.ResolveStatus));

        // And the board stops being a draft once the folder goes.
        Assert.True(DraftWorkbookStore.Discard(this.DraftsRoot, found.ExcelDataFile));
        Assert.False(DraftBoardSource.HasDraft(this.DraftsRoot, DraftRetirementTests.BoardKey));
    }

    // Case 2, first half.
    [Fact]
    public void A_draft_that_lost_its_workbook_is_kept_when_an_image_differs_from_stable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Issue 4.B.png", "the published scan");

        this.WriteDraftThatLostItsWorkbook();
        this.WriteFile(this.DraftFolder, "Issue 4.B.png", "a corrected scan");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // Case 2, second half.
    [Fact]
    public void A_draft_that_lost_its_workbook_is_kept_when_an_image_is_not_in_stable()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));

        this.WriteDraftThatLostItsWorkbook();
        this.WriteFile(this.DraftFolder, "Issue 5.png", "a scan nobody has published");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // Case 3: the draft's store was left behind - stable's bytes, or the contributor's own.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void A_draft_that_lost_its_workbook_is_retired_only_when_its_stored_bytes_are_in_stable(bool published)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Issue 4.B.png", "the published scan");

        this.WriteDraftThatLostItsWorkbook();
        StoredFiles.Put(this.DraftFolder, "Issue 4.B.png", published ? "the published scan" : "the contributor's own scan");

        Assert.Equal(published, DraftRetirement.IsRetirable(this.Status()));
    }

    // Case 4: the submission is still pending, or only in BETA.
    [Theory]
    [InlineData("pending")]
    [InlineData("merged")]
    public void A_draft_that_lost_its_workbook_is_kept_while_its_submission_is_not_published_to_stable(string state)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraftThatLostItsWorkbook();

        Assert.Empty(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, state)],
            this.ResolveStatus));
    }

    // Case 5.
    [Fact]
    public void A_draft_that_lost_its_workbook_is_kept_while_the_stable_workbook_is_not_downloaded()
    {
        this.WriteDraftThatLostItsWorkbook();

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // Case 6: with its workbook, the rows still decide, whatever the files say.
    [Fact]
    public void A_draft_that_still_has_its_workbook_is_judged_by_its_rows_as_before()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.Publish("Issue 4.B.png", "the published scan");

        this.WriteDraft(DraftRetirementTests.BoardWith("CPU, edited after submitting"));
        this.WriteFile(this.DraftFolder, "Issue 4.B.png", "the published scan");

        Assert.False(DraftRetirement.IsRetirable(this.Status()));
    }

    // ------------------------------------------------------------------ The stamp

    // ###########################################################################################
    // *** THE CHECK AND THE DELETE HAPPEN AT DIFFERENT MOMENTS. *** The comparison runs off the
    // UI thread and takes a while, long enough for the contributor to save into that very draft.
    // FindRetirableDrafts stamps the folder BEFORE comparing, and the caller deletes only if
    // IsUnchangedSince still holds.
    // ###########################################################################################
    [Fact]
    public void A_draft_edited_after_it_was_found_retirable_is_no_longer_unchanged()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        RetirableDraft found = Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")],
            this.ResolveStatus));

        Assert.True(DraftRetirement.IsUnchangedSince(found));

        // A save lands in the draft between the check and the delete.
        this.WriteFile(this.DraftFolder, "notes.txt", "written just now");

        Assert.False(DraftRetirement.IsUnchangedSince(found));
    }

    [Fact]
    public void The_found_draft_names_its_own_folder()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        RetirableDraft found = Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")],
            this.ResolveStatus));

        // The WORKBOOK key, which everything after the check is keyed by - not the receipt's id.
        Assert.Equal(DraftRetirementTests.BoardKey, found.ExcelDataFile);
        Assert.Equal(this.DraftFolder, found.Folder);
    }

    // ###########################################################################################
    // *** THE REPORTED BUG (owner, 2026-09-25): published to BETA, the synced board matched
    // the draft, and the draft stayed in the list. *** The application looked a receipt's board
    // id up as though it were a workbook path, found no draft, and so never retired one. This is
    // the search the application runs, with a receipt shaped as a real one is.
    // ###########################################################################################
    [Fact]
    public void A_published_receipt_naming_its_BOARD_finds_its_matching_draft()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        RetirableDraft found = Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Commodore/C64/250407", "published")],
            this.DataRoot,
            this.DraftsRoot,
            ["Commodore/C64/250425/Data C64 250425.xlsx", DraftRetirementTests.BoardKey]));

        Assert.Equal(DraftRetirementTests.BoardKey, found.ExcelDataFile);
    }

    // ###########################################################################################
    // *** A NEW BOARD'S DRAFT IS RETIRED ONCE ITS PUBLISHED BOARD IS HERE (owner request,
    // 2026-09-25): "People will either not know they can/should remove this or they forget, so
    // better clean-up when we can." ***
    //
    // Its draft is keyed by the name it was created with, and its publish writes the tree's
    // generation - so the two workbooks have DIFFERENT names, and the draft is found by its folder.
    // CRT downloads the published workbook only once the master lists the system, so it being here
    // means the contributor can open the published board instead.
    // ###########################################################################################
    private const string NewDraftKey = "Retro/Home Computer/Rev A/Data Home Computer Rev A.xlsx";
    private const string NewPublishedKey = "Retro/Home Computer/Rev A/Data Home Computer Rev A v2.0.0.xlsx";

    private void WriteNewBoard(BoardData draft, BoardData? published)
    {
        string draftPath = DraftFolderLayout.GetWorkbookPath(this.DraftsRoot, DraftRetirementTests.NewDraftKey);
        Directory.CreateDirectory(Path.GetDirectoryName(draftPath)!);
        BoardWorkbookWriter.Write(draftPath, draft);
        BoardDataReader.ClearCache(draftPath);

        DraftMarkerStore.Save(
            DraftFolderLayout.GetMarkerPath(this.DraftsRoot, DraftRetirementTests.NewDraftKey),
            new DraftMarker
            {
                BoardKey = DraftRetirementTests.NewDraftKey,
                BaseRevision = string.Empty,
                NewBoard = new NewBoardRegistration
                {
                    HardwareName = "Home Computer",
                    BoardName = "Rev A",
                    ExcelDataFile = DraftRetirementTests.NewDraftKey,
                },
                CreatedUtc = "2026-09-25T00:00:00Z",
            });

        if (published is not null)
        {
            string path = DraftBoardSource.PublishedPathOf(this.DataRoot, DraftRetirementTests.NewPublishedKey);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            BoardWorkbookWriter.Write(path, published);
            BoardDataReader.ClearCache(path);
        }
    }

    [Fact]
    public void A_NEW_boards_draft_is_retired_once_its_published_board_is_listed_and_matches()
    {
        this.WriteNewBoard(DraftRetirementTests.BoardWith("CPU"), published: DraftRetirementTests.BoardWith("CPU"));

        RetirableDraft found = Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Retro/Home Computer/Rev A", "published")],
            this.DataRoot,
            this.DraftsRoot,
            [DraftRetirementTests.NewPublishedKey]));

        // Named by the DRAFT's own key - what the discard, the table guard and the lists use.
        Assert.Equal(DraftRetirementTests.NewDraftKey, found.ExcelDataFile);
    }

    // Made before it was sent, as every new board's draft is: the time the marker keeps never holds it
    // back (code review, 2026-11-02).
    [Fact]
    public void A_NEW_boards_draft_sent_after_it_was_made_is_retired_as_ever()
    {
        this.WriteNewBoard(DraftRetirementTests.BoardWith("CPU"), published: DraftRetirementTests.BoardWith("CPU"));

        Assert.Single(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Retro/Home Computer/Rev A", "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) }],
            this.DataRoot,
            this.DraftsRoot,
            [DraftRetirementTests.NewPublishedKey]));
    }

    // Changed after it was sent, or changed by a maintainer before publishing: the draft still holds
    // something the published board does not say.
    [Fact]
    public void A_NEW_boards_draft_that_differs_from_the_published_board_is_kept()
    {
        this.WriteNewBoard(DraftRetirementTests.BoardWith("CPU"), published: DraftRetirementTests.BoardWith("MPU"));

        Assert.Empty(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Retro/Home Computer/Rev A", "published")],
            this.DataRoot,
            this.DraftsRoot,
            [DraftRetirementTests.NewPublishedKey]));
    }

    // Published, but the master does not list it yet: CRT has not downloaded the published
    // workbook and cannot show the board, so the draft is the only way to see it. Kept.
    [Fact]
    public void A_NEW_board_the_master_does_not_list_yet_keeps_its_draft()
    {
        this.WriteNewBoard(DraftRetirementTests.BoardWith("CPU"), published: null);

        Assert.Empty(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Retro/Home Computer/Rev A", "published")],
            this.DataRoot,
            this.DraftsRoot,
            []));
    }

    // A receipt for a board the application does not know is left alone - there is no way to tell
    // which draft it means, and keeping a draft is always the safe mistake.
    [Fact]
    public void A_receipt_for_a_board_the_app_does_not_know_retires_nothing()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        Assert.Empty(DraftRetirement.FindRetirableDrafts(
            [DraftRetirementTests.Receipt(1, "Commodore/C64/250407", "published")],
            this.DataRoot,
            this.DraftsRoot,
            ["Commodore/C64/250425/Data C64 250425.xlsx"]));
    }

    // ------------------------------------------------------------------ FindRetirableBoards

    [Fact]
    public void Only_a_PUBLISHED_receipt_whose_draft_matches_is_named()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published"),
            ],
            this.ResolveStatus);

        Assert.Equal([DraftRetirementTests.BoardKey], retirable);
    }

    [Fact]
    public void A_receipt_that_is_not_published_names_nothing_even_when_the_draft_matches()
    {
        // The draft IS identical here, so the only thing stopping retirement is the state - which
        // is what makes this the anti-vacuity partner of the test above.
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "approved"),
            ],
            this.ResolveStatus);

        Assert.Empty(retirable);
    }

    [Fact]
    public void A_board_with_SEVERAL_published_receipts_is_named_once()
    {
        // Ordinary: submit, get published, edit again, submit again. Two published receipts, one
        // folder - and DiscardDraft on an already-deleted folder would be a second pointless call.
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published"),
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, "published"),
            ],
            this.ResolveStatus);

        Assert.Single(retirable);
    }

    // ###########################################################################################
    // *** THE LATEST SUBMISSION DECIDES (code review, 2026-10-13). *** A contributor on the BETA
    // source: S1 is published to stable, the contributor keeps editing and sends S2, which is
    // approved into BETA. The local copy IS BETA's, so the draft matches it - and S1 being published
    // was enough to delete the draft. Then a maintainer pushed S2 back, and the contributor had no
    // draft to correct it from: exactly the case the 2026-09-27 decision ("merged no longer counts")
    // exists to prevent. Only when the board's LATEST submission is published is its draft finished.
    // ###########################################################################################
    [Fact]
    public void A_later_submission_still_in_BETA_keeps_the_draft_though_an_earlier_one_is_published()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 1, 0, 0, 0, TimeSpan.Zero) },
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, "merged") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) },
            ],
            this.ResolveStatus);

        Assert.Empty(retirable);

        // The partner: the same two, the later one published too, retire it.
        IReadOnlyList<string> both = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 1, 0, 0, 0, TimeSpan.Zero) },
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) },
            ],
            this.ResolveStatus);

        Assert.Single(both);
    }

    // ###########################################################################################
    // *** A LATER SEND THAT NEVER GOT ANYWHERE DOES NOT DECIDE (code review, 2026-10-14). *** S1 is
    // published to stable; S2 then never finished sending (CRT keeps that receipt), ran out of time
    // ("abandoned"), or was replaced by the contributor's own newer one ("withdrawn"). None of
    // those carries work into a data tree, now or later - yet as the LATEST receipt each kept the
    // draft for ever, identical to stable, with nothing telling the contributor why.
    // ###########################################################################################
    [Theory]
    [InlineData("uploading")]
    [InlineData("abandoned")]
    [InlineData("withdrawn")]
    public void A_later_send_that_never_got_anywhere_does_not_keep_a_draft_whose_earlier_submission_is_published(string state)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 1, 0, 0, 0, TimeSpan.Zero) },
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, state) with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) },
            ],
            this.ResolveStatus);

        Assert.Single(retirable);
    }

    // ###########################################################################################
    // A later submission the server no longer knows (a 404 - the data reset, for one) has no work
    // left to bring anywhere - unless it was last seen in BETA, where its work may still be: then it
    // decides as before, and the draft stays.
    // ###########################################################################################
    [Theory]
    [InlineData("pending", true)]
    [InlineData("changes_requested", true)]
    [InlineData("merged", false)]
    public void A_later_submission_the_server_no_longer_knows_decides_only_if_it_was_last_seen_in_BETA(string state, bool retired)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 1, 0, 0, 0, TimeSpan.Zero) },
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, state) with
                {
                    SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero),
                    NotFoundUtc = new DateTimeOffset(2026, 10, 6, 0, 0, 0, TimeSpan.Zero),
                },
            ],
            this.ResolveStatus);

        Assert.Equal(retired ? 1 : 0, retirable.Count);
    }

    // ###########################################################################################
    // The rule's other side: a later submission still WITH the maintainers - or sent back, or
    // turned down - decides, and keeps the draft: its work may be in the draft alone.
    // ###########################################################################################
    [Theory]
    [InlineData("pending")]
    [InlineData("changes_requested")]
    [InlineData("approved")]
    [InlineData("returned")]
    [InlineData("rejected")]
    public void A_later_submission_still_in_play_keeps_the_draft(string state)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        IReadOnlyList<string> retirable = DraftRetirement.FindRetirableBoards(
            [
                DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 1, 0, 0, 0, TimeSpan.Zero) },
                DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, state) with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) },
            ],
            this.ResolveStatus);

        Assert.Empty(retirable);
    }

    // ###########################################################################################
    // *** A DRAFT JUDGED "KEEP" IS NOT JUDGED AGAIN UNTIL SOMETHING MOVED (code review, 2026-10-13). ***
    // The minute check runs retirement each time, and a published draft that still differs (the
    // contributor kept working) was compared again every minute - two workbook parses and a byte
    // compare of every file. The verdict is remembered against the draft folder's and the published
    // folder's stamps; any change to either is a fresh comparison.
    // ###########################################################################################
    [Fact]
    public void A_kept_draft_is_compared_again_only_when_a_file_moved()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU, corrected"));

        // Written a while ago: a verdict is remembered only for folders whose writes have settled
        // (StampSettling, code review 2026-10-13) - files written this instant are compared again.
        foreach (string file in Directory.EnumerateFiles(this.thisWorkspace.Root, "*", SearchOption.AllDirectories))
            File.SetLastWriteTimeUtc(file, DateTime.UtcNow.AddMinutes(-5));

        SubmissionReceipt[] receipts = [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")];

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        int compared = DraftRetirement.ComparisonsForTests;

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        Assert.Equal(compared, DraftRetirement.ComparisonsForTests);

        // The contributor puts the published value back: compared again, and now retired.
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));

        Assert.Single(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        Assert.True(DraftRetirement.ComparisonsForTests > compared);
    }

    // ###########################################################################################
    // *** A DRAFT MADE AFTER THE DECIDING SUBMISSION WAS SENT HOLDS NONE OF ITS WORK (code review,
    // 2026-11-02). *** Equality with the published board was all this asked - and a draft made later
    // equals the published board until its first change. The contributor opens "Table view" on a board
    // whose last submission is published, which makes a draft to look at; a minute later the status
    // check found it identical, and it was deleted under the open table.
    // ###########################################################################################
    [Fact]
    public void A_draft_made_after_the_published_submission_was_sent_is_kept()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc: "2026-10-10T00:00:00Z");

        Assert.Empty(DraftRetirement.FindRetirableBoards(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) }],
            this.ResolveStatus));
    }

    // The rule that must hold: the draft the work was sent from IS retired once it reached stable.
    [Fact]
    public void A_draft_made_before_the_published_submission_was_sent_is_retired()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc: "2026-10-01T00:00:00Z");

        Assert.Single(DraftRetirement.FindRetirableBoards(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) }],
            this.ResolveStatus));
    }

    // A marker that does not say when it was made, or says something CRT cannot read, is judged as
    // before: by what it holds. So is a receipt that does not say when it was sent.
    [Theory]
    [InlineData("")]
    [InlineData("not a date")]
    public void A_marker_that_does_not_say_when_it_was_made_is_judged_by_what_the_draft_holds(string createdUtc)
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc);

        Assert.Single(DraftRetirement.FindRetirableBoards(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) }],
            this.ResolveStatus));
    }

    [Fact]
    public void A_receipt_that_does_not_say_when_it_was_sent_is_judged_by_what_the_draft_holds()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc: "2026-10-10T00:00:00Z");

        Assert.Single(DraftRetirement.FindRetirableBoards(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")],
            this.ResolveStatus));
    }

    // ###########################################################################################
    // A "keep" for being made later is about the RECEIPT, which is no part of the stamps a kept verdict
    // is remembered against: remembered, the draft's own later submission reaching stable - with
    // nothing in either folder moved since - would have kept it for good.
    // ###########################################################################################
    [Fact]
    public void A_draft_kept_for_being_made_later_is_retired_once_a_later_submission_of_it_is_published()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc: "2026-10-10T00:00:00Z");

        // Written a while ago, so a verdict could be remembered (StampSettling).
        foreach (string file in Directory.EnumerateFiles(this.thisWorkspace.Root, "*", SearchOption.AllDirectories))
            File.SetLastWriteTimeUtc(file, DateTime.UtcNow.AddMinutes(-5));

        SubmissionReceipt earlier = DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) };
        SubmissionReceipt later = DraftRetirementTests.Receipt(2, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 15, 0, 0, 0, TimeSpan.Zero) };

        Assert.Empty(DraftRetirement.FindRetirableBoards([earlier], this.ResolveStatus));
        Assert.Single(DraftRetirement.FindRetirableBoards([earlier, later], this.ResolveStatus));
    }

    // And the new condition costs no comparison: it is read off the marker.
    [Fact]
    public void A_draft_made_later_is_kept_without_comparing_anything()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"), createdUtc: "2026-10-10T00:00:00Z");

        int compared = DraftRetirement.ComparisonsForTests;

        Assert.Empty(DraftRetirement.FindRetirableBoards(
            [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published") with { SentUtc = new DateTimeOffset(2026, 10, 5, 0, 0, 0, TimeSpan.Zero) }],
            this.ResolveStatus));

        Assert.Equal(compared, DraftRetirement.ComparisonsForTests);
    }

    // ###########################################################################################
    // *** A KEEP FOR BYTES ON THEIR WAY IS NOT REMEMBERED (code review, 2026-11-02). *** A check runs
    // mid-download, or after a sync that failed part-way: the board file lists a file whose bytes have
    // not reached the tree's store, so the draft is kept. The store is in neither folder a verdict is
    // stamped by, so when the bytes arrived nothing "moved", and every later check that run reused the
    // keep - the one right after the sync included.
    // ###########################################################################################
    [Fact]
    public void A_draft_kept_because_the_published_files_bytes_have_not_arrived_is_retired_once_they_have()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        BoardFiles.Change(this.PublishedWorkbook, document => document.Files.Add(StoredFiles.EntryFor("Images/Sheet1.png", "the new scan")));
        BoardDataReader.ClearCache(this.PublishedWorkbook);

        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));
        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "Images/Sheet1.png", "the new scan"));

        // Written a while ago, so a verdict could be remembered (StampSettling).
        foreach (string file in Directory.EnumerateFiles(this.thisWorkspace.Root, "*", SearchOption.AllDirectories))
            File.SetLastWriteTimeUtc(file, DateTime.UtcNow.AddMinutes(-5));

        SubmissionReceipt[] receipts = [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")];

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));

        // The download finishes: only the tree's store moved.
        StoredFiles.Put(this.DataRoot, "Images/Sheet1.png", "the new scan");

        Assert.Single(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
    }

    // ###########################################################################################
    // The saving a remembered keep exists for stands. Bytes in the draft that the published board names
    // nowhere are the contributor's own and nothing is on its way: such a keep is remembered - a draft
    // that lost its board file here, where the file list cannot say so first. And the partner of the
    // first half: a keep for a difference in the rows, whose stored file is absent from the tree too, is
    // remembered as well - it is no download that would end it.
    // ###########################################################################################
    [Fact]
    public void A_keep_for_bytes_the_published_board_does_not_name_is_remembered()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        this.WriteDraftThatLostItsWorkbook();
        StoredFiles.Put(this.DraftFolder, "Issue 4.B.png", "the contributor's own scan");

        foreach (string file in Directory.EnumerateFiles(this.thisWorkspace.Root, "*", SearchOption.AllDirectories))
            File.SetLastWriteTimeUtc(file, DateTime.UtcNow.AddMinutes(-5));

        SubmissionReceipt[] receipts = [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")];

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        int compared = DraftRetirement.ComparisonsForTests;

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        Assert.Equal(compared, DraftRetirement.ComparisonsForTests);
    }

    [Fact]
    public void A_keep_for_a_changed_row_is_remembered_though_a_stored_file_is_not_in_the_tree_yet()
    {
        this.WritePublished(DraftRetirementTests.BoardWith("CPU"));
        BoardFiles.Change(this.PublishedWorkbook, document => document.Files.Add(StoredFiles.EntryFor("Images/Sheet1.png", "the new scan")));
        BoardDataReader.ClearCache(this.PublishedWorkbook);

        this.WriteDraft(DraftRetirementTests.BoardWith("CPU, edited after sending"));
        this.ListInDraft(StoredFiles.Put(this.DraftFolder, "Images/Sheet1.png", "the new scan"));

        foreach (string file in Directory.EnumerateFiles(this.thisWorkspace.Root, "*", SearchOption.AllDirectories))
            File.SetLastWriteTimeUtc(file, DateTime.UtcNow.AddMinutes(-5));

        SubmissionReceipt[] receipts = [DraftRetirementTests.Receipt(1, DraftRetirementTests.BoardId, "published")];

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        int compared = DraftRetirement.ComparisonsForTests;

        Assert.Empty(DraftRetirement.FindRetirableBoards(receipts, this.ResolveStatus));
        Assert.Equal(compared, DraftRetirement.ComparisonsForTests);
    }

    [Fact]
    public void An_absent_receipt_list_names_nothing_rather_than_throwing()
    {
        // Called on the launch path for every user, including one who has never submitted.
        Assert.Empty(DraftRetirement.FindRetirableBoards(null, this.ResolveStatus));
        Assert.Empty(DraftRetirement.FindRetirableBoards([], this.ResolveStatus));
    }

    // ------------------------------------------------------------------ helpers

    private DraftStatus? Status() =>
        DraftStatusReader.Resolve(this.DataRoot, this.DraftsRoot, DraftRetirementTests.BoardKey);

    // The lookup the application makes: a receipt's board id, among the boards it knows.
    private DraftStatus? ResolveStatus(string boardId) =>
        DraftStatusReader.ResolveForBoard(this.DataRoot, this.DraftsRoot, boardId, [DraftRetirementTests.BoardKey]);

    private static SubmissionReceipt Receipt(long id, string boardId, string state) => new()
    {
        SubmissionId = id,
        BoardId = boardId,
        LastKnownState = state,
    };

    private string DraftWorkbook =>
        DraftFolderLayout.GetWorkbookPath(this.DraftsRoot, DraftRetirementTests.BoardKey);

    private string PublishedWorkbook =>
        DraftBoardSource.PublishedPathOf(this.DataRoot, DraftRetirementTests.BoardKey);

    private string DraftFolder => Path.GetDirectoryName(this.DraftWorkbook)!;

    // A file of the published board: its bytes in the tree's store, its name in the board file.
    private void Publish(string name, string content)
    {
        BoardDocument.StoredFileRow file = StoredFiles.Put(this.DataRoot, name, content);
        BoardFiles.Change(this.PublishedWorkbook, document => document.Files.Add(file));
        BoardDataReader.ClearCache(this.PublishedWorkbook);
    }

    private void WriteFile(string folder, string relative, string content)
    {
        string path = Path.Combine(folder, relative);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, content);
    }

    private void WriteCalibration(string workbookPath, double offsetX) =>
        BoardComponentHighlightStorage.SaveKiCadCalibration(
            workbookPath, "Sheet 1", "board.kicad_pcb", offsetX, 20, 1.5, 1.5, mirrorX: false, mirrorY: false);

    // Calibrations are keyed per schematic and collected through the board's schematic list, so
    // a calibration test needs a board that has one.
    private static BoardData BoardWithSchematic(string description)
    {
        BoardData board = DraftRetirementTests.BoardWith(description);
        board.Schematics.Add(new BoardSchematicEntry { SchematicName = "Sheet 1" });
        return board;
    }

    private static BoardData BoardWith(string description) => new()
    {
        RevisionDate = "2026-09-01",
        Components =
        [
            new ComponentEntry { BoardLabel = "U8", Description = description },
        ],
    };

    private void WritePublished(BoardData board)
    {
        string path = DraftBoardSource.PublishedPathOf(this.DataRoot, DraftRetirementTests.BoardKey);

        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        BoardWorkbookWriter.Write(path, board);

        // The reader caches by path, and these tests write several boards to the same path across
        // one run.
        BoardDataReader.ClearCache(path);
    }

    // Writes the draft workbook AND the marker that makes the folder a draft - a workbook alone is
    // not a draft, which is the rule DraftBoardSource exists to enforce.
    private void WriteDraft(BoardData board, string createdUtc = "2026-09-23T00:00:00Z")
    {
        string path = DraftFolderLayout.GetWorkbookPath(this.DraftsRoot, DraftRetirementTests.BoardKey);

        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        BoardWorkbookWriter.Write(path, board);
        BoardDataReader.ClearCache(path);

        DraftMarkerStore.Save(
            DraftFolderLayout.GetMarkerPath(this.DraftsRoot, DraftRetirementTests.BoardKey),
            new DraftMarker
            {
                BoardKey = DraftRetirementTests.BoardKey,
                BaseRevision = "2026-09-01",
                NewBoard = null,
                CreatedUtc = createdUtc,
            });
    }

    // What a discard that stopped after the workbook leaves: the marker, and no workbook beside it.
    private void WriteDraftThatLostItsWorkbook()
    {
        this.WriteDraft(DraftRetirementTests.BoardWith("CPU"));
        File.Delete(this.DraftWorkbook);
    }
}
