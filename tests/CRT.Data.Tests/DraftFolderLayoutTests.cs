using System.IO;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// Where everything lives inside a draft folder (NewContributeStrategy.md Phase 6).
//
// The whole point of the layout is that a draft folder is INDISTINGUISHABLE from a published
// board folder, so most of these tests are about the draft using the published names and
// positions rather than draft-specific ones.
//
// Pure path logic - no filesystem access, which is why none of these needs a TempWorkspace.
// ###########################################################################################
public sealed class DraftFolderLayoutTests
{
    // Built for THIS machine, never a literal @"C:\..." - see TestPathLiteralTests.
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "Drafts");
    private const string Board = "Commodore/C64/250407/Data C64 250407.xlsx";

    [Fact]
    public void The_board_folder_mirrors_the_published_tree_layout()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407"),
            DraftFolderLayout.GetBoardFolder(Root, Board));
    }

    // ###########################################################################################
    // *** THE SAME FILE NAME THE PUBLISHED BOARD USES - IN CRT 4.0, board.json (2026-10-24). ***
    //
    // The request was that the folder be indistinguishable from a real board, so the draft's
    // board file is named as the 4.0 tree names every board's, whatever file name the board's
    // identity carries (an Excel-era one included).
    // ###########################################################################################
    [Fact]
    public void The_board_file_keeps_the_PUBLISHED_file_name()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", DataTreeLayout.BoardFileName),
            DraftFolderLayout.GetWorkbookPath(Root, Board));
    }

    // The highlights, calibrations and renames the Excel generations kept in a JSON sidecar are
    // in the board file itself - so "the sidecar" of a draft IS its board file, and nothing may
    // treat it as a second file to copy or delete beside it.
    [Fact]
    public void The_sidecar_is_the_board_file_itself()
    {
        Assert.Equal(
            DraftFolderLayout.GetWorkbookPath(Root, Board),
            DraftFolderLayout.GetSidecarPath(Root, Board));
    }

    // Beside the workbook, with the exact name published boards use - the Wiki's
    // Scope-baseline-folder page names it, so a different spelling here would be a folder no
    // published board has.
    [Fact]
    public void The_scope_baseline_folder_sits_beside_the_workbook_with_the_published_name()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", "Scope baseline"),
            DraftFolderLayout.GetScopeBaselineFolder(Root, Board));

        Assert.Equal(
            Path.GetDirectoryName(DraftFolderLayout.GetWorkbookPath(Root, Board)),
            Path.GetDirectoryName(DraftFolderLayout.GetScopeBaselineFolder(Root, Board)));
    }

    // ###########################################################################################
    // The folder created up front must be the SAME folder a row's baseline image resolves into.
    // Asserted through GetReferencedFilePath rather than a second hand-built path, so the created
    // folder and the file resolution cannot drift apart without this failing.
    // ###########################################################################################
    [Fact]
    public void A_baseline_image_row_resolves_INTO_the_scope_baseline_folder()
    {
        string resolved = DraftFolderLayout.GetReferencedFilePath(
            Root,
            Board,
            "Commodore/C64/250407/Scope baseline/U1_1_PAL.png");

        Assert.Equal(
            DraftFolderLayout.GetScopeBaselineFolder(Root, Board),
            Path.GetDirectoryName(resolved));
    }

    [Fact]
    public void The_scope_baseline_folder_is_empty_when_the_board_cannot_be_resolved()
    {
        Assert.Equal(string.Empty, DraftFolderLayout.GetScopeBaselineFolder(string.Empty, Board));
        Assert.Equal(string.Empty, DraftFolderLayout.GetScopeBaselineFolder(Root, "no-folder.xlsx"));
    }

    [Fact]
    public void The_marker_sits_at_the_board_folder_root()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", ".crt-draft.json"),
            DraftFolderLayout.GetMarkerPath(Root, Board));
    }

    // ###########################################################################################
    // *** THE ONE GENUINELY SUBTLE RULE IN THIS CLASS. ***
    //
    // A BoardData row stores a file as a path from the DATA ROOT
    // ("Commodore/C64/250407/Sheet1.png"), because that is what the published tree needs. Inside a
    // draft folder the board's own three segments ARE the folder, so they have to be stripped -
    // otherwise the bytes land at "<draft>/Commodore/C64/250407/Commodore/C64/250407/Sheet1.png"
    // and every image in the draft points at nothing.
    // ###########################################################################################
    [Fact]
    public void A_referenced_file_has_the_boards_OWN_prefix_stripped()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", "Sheet1.png"),
            DraftFolderLayout.GetReferencedFilePath(Root, Board, "Commodore/C64/250407/Sheet1.png"));
    }

    [Fact]
    public void A_referenced_file_in_a_SUBFOLDER_keeps_its_subfolder()
    {
        // "KiCad data/" and similar. Stripping the board prefix must not flatten what is below it.
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", "KiCad data", "board.kicad_pcb"),
            DraftFolderLayout.GetReferencedFilePath(
                Root, Board, "Commodore/C64/250407/KiCad data/board.kicad_pcb"));
    }

    // ###########################################################################################
    // *** A SHARED FILE IS DELIBERATELY NOT GIVEN A DRAFT LOCATION. ***
    //
    // A manufacturer "Shared files" image is referenced by many boards. Copying one into a draft
    // would FORK it, and a later edit to the draft's copy would silently fail to reach the boards
    // that actually share it. Empty means "leave it where it is" - it keeps resolving against
    // Data/ exactly as it always did.
    // ###########################################################################################
    [Fact]
    public void A_file_belonging_to_ANOTHER_board_gets_no_draft_location()
    {
        Assert.Equal(
            string.Empty,
            DraftFolderLayout.GetReferencedFilePath(Root, Board, "Commodore/Shared files/7805.jpg"));

        Assert.Equal(
            string.Empty,
            DraftFolderLayout.GetReferencedFilePath(Root, Board, "Generic shared files/74LS00.png"));
    }

    [Fact]
    public void A_file_under_a_DIFFERENT_board_of_the_same_hardware_is_also_shared()
    {
        // Same manufacturer and hardware, different board - still not this board's to own.
        Assert.Equal(
            string.Empty,
            DraftFolderLayout.GetReferencedFilePath(Root, Board, "Commodore/C64/250425/Sheet1.png"));
    }

    // ###########################################################################################
    // Case-insensitive, matching how the rest of the app compares these paths. A workbook
    // hand-edited to say "commodore/..." names the same folder on Windows, and refusing to
    // recognise it would silently treat every one of that board's own files as shared - so they
    // would all stop being copied, with no error anywhere.
    // ###########################################################################################
    [Fact]
    public void The_board_prefix_is_matched_case_insensitively()
    {
        Assert.Equal(
            Path.Combine(Root, "Commodore", "C64", "250407", "Sheet1.png"),
            DraftFolderLayout.GetReferencedFilePath(Root, Board, "commodore/c64/250407/Sheet1.png"));
    }

    [Fact]
    public void An_unusable_input_resolves_to_EMPTY_rather_than_a_bogus_path()
    {
        // Callers treat empty as "no draft folder available". A bogus path would be far worse:
        // it would be created, and files would be written somewhere nobody looks.
        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(string.Empty, Board));
        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(Root, string.Empty));
        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(Root, "loose-file.xlsx"));
        Assert.Equal(string.Empty, DraftFolderLayout.GetReferencedFilePath(Root, Board, null));
    }

    // ###########################################################################################
    // *** AN IDENTITY CAN COME OUT OF A FILE SOMEBODY HANDED OVER (code review, 2026-11-02 - Security). ***
    // A draft folder put into Drafts/ by hand carries a marker naming its board, read at every launch. A
    // first segment "\\host\share\x" replaced the root in Path.Combine, so Directory.Exists opened SMB to
    // that machine and handed it the Windows sign-in's NTLM hash, with nothing pressed; ".." climbed out.
    // ###########################################################################################
    [Theory]
    [InlineData("\\\\host\\share\\x/C64/250407/board.json")] // windows-path-literal: a hostile identity, refused on every OS
    [InlineData("C:\\Windows/C64/250407/board.json")] // windows-path-literal: a hostile identity, refused on every OS
    [InlineData("C:/Windows/System32/board.json")] // windows-path-literal: a hostile identity, refused on every OS
    [InlineData("Commodore\\..\\..\\Outside/250407/board.json")] // windows-path-literal: a hostile identity, refused on every OS
    [InlineData("../../Outside/250407/board.json")]
    [InlineData("Commodore/../../Outside/board.json")]
    [InlineData("Commodore/./250407/board.json")]
    public void An_identity_that_could_lead_out_of_the_drafts_root_resolves_to_EMPTY(string identity)
    {
        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(Root, identity));
        Assert.Equal(string.Empty, DraftFolderLayout.GetWorkbookPath(Root, identity));
        Assert.Equal(string.Empty, DraftFolderLayout.GetMarkerPath(Root, identity));
    }

    // Only the folders are asked about: the file name goes, and any board name a folder can have stays.
    [Theory]
    [InlineData("Commodore/C64/250407/Data C64 250407.xlsx")]
    [InlineData("Commodore/Commodore 64 (PAL)/KU-14194HB/board.json")]
    [InlineData("Sinclair/ZX Spectrum 48K+/Issue 4B/board.json")]
    [InlineData("Commodore/C64/250407/C:odd name.xlsx")]
    public void An_identity_of_ordinary_folders_is_taken_whatever_its_file_is_called(string identity)
    {
        Assert.NotEqual(string.Empty, DraftFolderLayout.GetBoardFolder(Root, identity));

        Assert.NotEqual(string.Empty, DraftFolderLayout.GetBoardFolder(Root, identity, out string whyNone));
        Assert.Empty(whyNone);
    }

    // A draft left out for its folder is logged with WHY (code review loop, 2026-12-17): a new board's
    // draft made on Linux as "Aux .2", before a device's name was judged by its first dot, was left out
    // with only "names no folder" said.
    [Fact]
    public void An_identity_refused_says_what_is_wrong_with_its_folder()
    {
        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(Root, "Commodore/Aux .2/250407/board.json", out string whyNone));
        Assert.Contains("[Aux]", whyNone, StringComparison.Ordinal);
        Assert.Contains("device", whyNone, StringComparison.Ordinal);

        Assert.Equal(string.Empty, DraftFolderLayout.GetBoardFolder(Root, "loose-file.xlsx", out whyNone));
        Assert.NotEmpty(whyNone);
    }

    // ###########################################################################################
    // The marker must never be treated as board content - see DraftFolderLayout's own header for
    // the two independent mechanisms keeping it out of a submission. This is the second one.
    // ###########################################################################################
    [Fact]
    public void The_MARKER_is_recognised_as_draft_only_wherever_it_is_found()
    {
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(".crt-draft.json"));

        // A full path in THIS machine's own form, as the app hands it over. Built with Path.Combine,
        // never a literal @"C:\..." - on the Linux CI runner a backslash is not a separator, so the
        // whole literal read as one file name and the test failed there alone.
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(
            Path.Combine(Path.GetTempPath(), "Drafts", "Commodore", "C64", "250407", ".crt-draft.json")));

        // Case-insensitively, since the filesystem is.
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(".CRT-Draft.JSON"));
    }

    [Fact]
    public void Ordinary_board_files_are_NOT_draft_only()
    {
        Assert.False(DraftFolderLayout.IsDraftOnlyFile("Data C64 250407.xlsx"));
        Assert.False(DraftFolderLayout.IsDraftOnlyFile("Data C64 250407.json"));
        Assert.False(DraftFolderLayout.IsDraftOnlyFile("Sheet1.png"));
        Assert.False(DraftFolderLayout.IsDraftOnlyFile(string.Empty));
    }

    // ###########################################################################################
    // *** THE BASE AND EVERY TEMPORARY FILE CRT WRITES THROUGH ARE BOOKKEEPING TOO (code review,
    // 2026-10-13). *** A crash between a workbook's write and its move left "<workbook>.writing.tmp"
    // behind; it counted as the contributor's work and kept the draft from ever being retired.
    // ###########################################################################################
    [Fact]
    public void The_base_and_crts_temporary_files_are_draft_only()
    {
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(DraftFolderLayout.DraftBaseFileName));
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(".crt-draft.json.tmp"));
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(".crt-writing-Data C64 250407.xlsx"));

        // Left behind by a CRT from before the temporary got its ".crt-" name.
        Assert.True(DraftFolderLayout.IsDraftOnlyFile("Data C64 250407.xlsx.writing.tmp"));
    }

    [Fact]
    public void A_temporary_path_is_beside_its_file_and_is_bookkeeping()
    {
        string workbook = Path.Combine(Path.GetTempPath(), "Drafts", "Commodore", "C64", "250407", "Data C64 250407.xlsx");
        string temporary = DraftFolderLayout.TemporaryPathFor(workbook);

        Assert.Equal(Path.GetDirectoryName(workbook), Path.GetDirectoryName(temporary));
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(temporary));
        Assert.NotEqual(workbook, temporary);

        string marker = Path.Combine(Path.GetTempPath(), ".crt-draft.json");
        Assert.True(DraftFolderLayout.IsDraftOnlyFile(DraftFolderLayout.TemporaryPathFor(marker)));
    }
}
