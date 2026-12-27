using System;
using System.IO;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// DraftMarkerStore - the ".crt-draft.json" marker that makes a folder under Drafts/ a draft.
//
// *** THE MARKER KEEPS THE NAMES IT HAD BEFORE "SYSTEM" BECAME "BOARD" (owner decision,
// 2026-10-09). *** Every draft already on a contributor's disk has a marker naming its board
// "SystemKey" and a draft-only board's registration "NewSystem". A marker that no longer read
// would turn the draft into an unknown folder - the contributor's edits would stop being theirs -
// so the code says BoardKey and NewBoard while the file keeps the old names.
// ###########################################################################################
public sealed class DraftMarkerStoreTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    [Fact]
    public void A_marker_written_before_the_rename_still_names_its_board_and_registration()
    {
        string path = this.thisWorkspace.WriteFile(
            Path.Combine("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName),
            """
            {
              "SystemKey": "Commodore/C64/250407/C64 250407.xlsx",
              "BaseRevision": "2026-October-1",
              "NewSystem": {
                "HardwareName": "Commodore 64",
                "BoardName": "250407",
                "ExcelDataFile": "Commodore/C64/250407/C64 250407.xlsx"
              },
              "CreatedUtc": "2026-10-01T12:00:00.0000000Z"
            }
            """);

        DraftMarker? marker = DraftMarkerStore.Load(path);

        Assert.NotNull(marker);
        Assert.Equal("Commodore/C64/250407/C64 250407.xlsx", marker!.BoardKey);
        Assert.True(marker.IsNewBoard);
        Assert.Equal(("Commodore 64", "250407"), (marker.NewBoard!.HardwareName, marker.NewBoard.BoardName));
    }

    // ###########################################################################################
    // *** A MARKER HELD FOR A MOMENT IS WAITED FOR (found by running a new board's rename over and over,
    // 2026-11-02: refused about once in 64 runs, "Access to the path is denied"). *** Windows will not
    // replace a file something has open, and a virus scanner opens what was just written or moved. Let go
    // of at the first pause, so nothing here hangs on how fast the machine is.
    // ###########################################################################################
    [Fact]
    public void A_marker_held_for_a_moment_is_still_saved()
    {
        string path = this.thisWorkspace.Path_("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName);
        DraftMarkerStore.Save(path, new DraftMarker { BoardKey = "Commodore/C64/250407/board.json" });

        using var held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);

        DraftMarkerStore.Save(path, new DraftMarker { BoardKey = "Commodore/C64/250425/board.json" }, _ => held.Dispose());

        Assert.Equal("Commodore/C64/250425/board.json", DraftMarkerStore.Load(path)!.BoardKey);
    }

    // ###########################################################################################
    // *** THE NEW MARKER IS ON THE DISK BEFORE IT REPLACES THE OLD ONE (code review, 2026-12-07). *** Renamed first and
    // written to the disk whenever the system got to it, a power cut between left a marker of zeros - and a folder with no
    // marker that can be read is no draft, its work no longer the contributor's. The flush is asked of the temporary
    // holding the new marker while the marker is still the old one.
    // ###########################################################################################
    [Fact]
    public void The_new_marker_is_flushed_to_disk_before_it_replaces_the_old()
    {
        string path = this.thisWorkspace.Path_("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName);
        DraftMarkerStore.Save(path, new DraftMarker { BoardKey = "Commodore/C64/250407/board.json" });
        var flushed = new List<string>();

        DraftMarkerStore.Save(path, new DraftMarker { BoardKey = "Commodore/C64/250425/board.json" }, _ => { }, temporary =>
        {
            flushed.Add(temporary);
            Assert.Contains("250425", File.ReadAllText(temporary), StringComparison.Ordinal);
            Assert.Equal("Commodore/C64/250407/board.json", DraftMarkerStore.Load(path)!.BoardKey);
        });

        Assert.Single(flushed);
        Assert.Equal("Commodore/C64/250425/board.json", DraftMarkerStore.Load(path)!.BoardKey);
    }

    [Fact]
    public void A_marker_is_written_with_the_names_every_CRT_reads()
    {
        string path = this.thisWorkspace.Path_("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName);

        DraftMarkerStore.Save(path, new DraftMarker
        {
            BoardKey = "Commodore/C64/250407/C64 250407.xlsx",
            NewBoard = new NewBoardRegistration { HardwareName = "Commodore 64", BoardName = "250407" },
        });

        string written = File.ReadAllText(path);

        Assert.Contains("\"SystemKey\"", written, StringComparison.Ordinal);
        Assert.Contains("\"NewSystem\"", written, StringComparison.Ordinal);
        Assert.DoesNotContain("BoardKey", written, StringComparison.Ordinal);
        Assert.DoesNotContain("\"NewBoard\"", written, StringComparison.Ordinal);
        Assert.Equal("Commodore/C64/250407/C64 250407.xlsx", DraftMarkerStore.Load(path)!.BoardKey);
    }

    // ###########################################################################################
    // *** EVERY CHANGE OF A MARKER LANDS, HOWEVER MANY COME AT ONCE (code review, 2026-11-24). *** The wish for no credit is
    // noted with a save on the pool, while "I have looked at this" or the new board's credits change the same file: each read
    // the marker before the other wrote it, and the later write dropped the other's field. Update is one step each.
    // ###########################################################################################
    [Fact]
    public void Changes_of_a_marker_made_at_once_all_land()
    {
        string path = this.thisWorkspace.Path_("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName);
        DraftMarkerStore.Save(path, new DraftMarker { BoardKey = "Commodore/C64/250407/board.json" });

        System.Threading.Tasks.Parallel.For(0, 4, writer =>
        {
            for (int change = 0; change < 15; change++)
            {
                string note = $"{writer}-{change}";
                Assert.NotNull(DraftMarkerStore.Update(path, marker => marker with { CreditsOffered = [.. marker.CreditsOffered ?? [], note] }));
            }
        });

        DraftMarker written = DraftMarkerStore.Load(path)!;

        Assert.Equal(60, written.CreditsOffered!.Count);
        Assert.Equal("Commodore/C64/250407/board.json", written.BoardKey);
    }

    [Fact]
    public void No_marker_is_no_change()
    {
        string path = this.thisWorkspace.Path_("Drafts", "Commodore", "C64", "250407", DraftFolderLayout.DraftMarkerFileName);

        Assert.Null(DraftMarkerStore.Update(path, marker => marker with { NoCreditForWork = true }));
        Assert.False(File.Exists(path));
    }
}
