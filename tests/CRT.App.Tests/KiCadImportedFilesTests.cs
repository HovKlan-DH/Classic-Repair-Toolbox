using System.IO;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// KiCadImportedFiles - copying a picked KiCad project into a draft's "KiCad data" folder, and the
// lines the "KiCad data" panel says. Its TryRemove and the tests of what it refused went on
// 2026-12-07 (code review): nothing had called it since CRT 4.0's drafts list their files.
// ###########################################################################################
public sealed class KiCadImportedFilesTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    private string BoardFolder => Path.Combine(this.thisWorkspace.Root, "Drafts", "Test Manu4", "HW4", "Board4");

    private string KiCadFolder => Path.Combine(this.BoardFolder, "KiCad data");

    public void Dispose() => this.thisWorkspace.Dispose();

    private string Write(string folder, string relative)
    {
        string full = Path.Combine(folder, relative.Replace('/', Path.DirectorySeparatorChar));
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        File.WriteAllText(full, "(kicad_sch)");
        return full;
    }

    // ------------------------------------------------------------------ copying a project IN

    private string SourceFolder => Path.Combine(this.thisWorkspace.Root, "My KiCad project");

    [Fact]
    public void A_project_is_copied_in_with_its_sub_folders_and_overwrites_what_was_there()
    {
        string pcb = this.Write(this.SourceFolder, "Open128.kicad_pcb");
        string page = this.Write(this.SourceFolder, "Pages/vic.kicad_sch");
        File.WriteAllText(pcb, "(kicad_pcb new)");

        string old = this.Write(this.KiCadFolder, "Open128.kicad_pcb");

        (int copied, bool complete) = KiCadImportedFiles.CopyIn(this.SourceFolder, [pcb, page], this.KiCadFolder);

        Assert.Equal(2, copied);
        Assert.True(complete);
        Assert.Equal("(kicad_pcb new)", File.ReadAllText(old));
        Assert.True(File.Exists(Path.Combine(this.KiCadFolder, "Pages", "vic.kicad_sch")));
    }

    // ###########################################################################################
    // *** A COPY THAT STOPS PART-WAY SAYS HOW FAR IT GOT (code review, 2026-10-10). *** The files
    // before the one that failed are already overwritten, so the window must count the draft as
    // changed - a plain "failed" left the board on screen drawing the old project. A FOLDER where
    // the second file goes makes that copy fail on every system.
    // ###########################################################################################
    [Fact]
    public void A_copy_that_stops_part_way_says_how_many_files_it_copied()
    {
        string first = this.Write(this.SourceFolder, "a.kicad_pcb");
        string second = this.Write(this.SourceFolder, "b.kicad_sch");
        Directory.CreateDirectory(Path.Combine(this.KiCadFolder, "b.kicad_sch"));

        (int copied, bool complete) = KiCadImportedFiles.CopyIn(this.SourceFolder, [first, second], this.KiCadFolder);

        Assert.Equal(1, copied);
        Assert.False(complete);
        Assert.True(File.Exists(Path.Combine(this.KiCadFolder, "a.kicad_pcb")));
    }

    // A board with published KiCad data and no import of the draft's own HAS KiCad data - "No KiCad
    // data imported yet" said otherwise (owner report, 2026-10-29). The draft's own imports are counted
    // as before.
    [Fact]
    public void The_file_list_line_says_the_board_has_KiCad_data_when_only_the_published_files_are_there()
    {
        Assert.Equal("No KiCad data imported yet.", KiCadImportedFiles.StateLine(draftFiles: 0, publishedFiles: 0));
        Assert.StartsWith("The board has KiCad data already - 1 published KiCad file.", KiCadImportedFiles.StateLine(draftFiles: 0, publishedFiles: 1), StringComparison.Ordinal);
        Assert.StartsWith("The board has KiCad data already - 25 published KiCad files.", KiCadImportedFiles.StateLine(draftFiles: 0, publishedFiles: 25), StringComparison.Ordinal);
        Assert.Equal("1 KiCad file imported:", KiCadImportedFiles.StateLine(draftFiles: 1, publishedFiles: 25));
        Assert.Equal("3 KiCad files imported:", KiCadImportedFiles.StateLine(draftFiles: 3, publishedFiles: 0));
    }

    // The green badges are NET NAMES, counted as such (owner request, 2026-10-29) - and nothing said
    // while none is in green. Here since 2026-10-30 (code review: pure wording belongs in Handlers/).
    [Fact]
    public void The_sentence_under_the_net_names_counts_the_ones_in_green_as_net_names()
    {
        Assert.Equal(string.Empty, KiCadImportedFiles.UsedNetNamesSentence(0));
        Assert.Equal(string.Empty, KiCadImportedFiles.UsedNetNamesSentence(-1));
        Assert.Equal(" The 1 net in green is already used by an important KiCad signal.", KiCadImportedFiles.UsedNetNamesSentence(1));
        Assert.Equal(" The 45 nets in green are already used by an important KiCad signal.", KiCadImportedFiles.UsedNetNamesSentence(45));
    }

    // The report reads the published KiCad data too, and says so - only then.
    [Fact]
    public void The_report_says_it_read_the_published_KiCad_data_only_when_it_did()
    {
        Assert.Equal(string.Empty, KiCadImportedFiles.ReportSourceLine(publishedFiles: 0, draftFiles: 3));
        Assert.Equal(string.Empty, KiCadImportedFiles.ReportSourceLine(publishedFiles: 0, draftFiles: 0));
        Assert.Contains("published KiCad data - your draft has none of its own", KiCadImportedFiles.ReportSourceLine(publishedFiles: 2, draftFiles: 0));
        Assert.Contains("published KiCad data together with your draft's", KiCadImportedFiles.ReportSourceLine(publishedFiles: 2, draftFiles: 1));
    }

    // After Remove: a file the published board has is back to the published one, and says so; a
    // file only the draft had is gone, and importing it again brings it back (code review, 2026-10-25).
    [Fact]
    public void The_line_after_Remove_says_whether_the_published_file_is_used_again()
    {
        string back = KiCadImportedFiles.RemovedLine("Pages/vic.kicad_sch", backToPublished: true);
        string gone = KiCadImportedFiles.RemovedLine("Pages/vic.kicad_sch", backToPublished: false);

        Assert.Contains("[Pages/vic.kicad_sch]", back, StringComparison.Ordinal);
        Assert.Contains("the published file is used again", back, StringComparison.Ordinal);
        Assert.DoesNotContain("import it again", back, StringComparison.Ordinal);

        Assert.Contains("[Pages/vic.kicad_sch]", gone, StringComparison.Ordinal);
        Assert.Contains("import it again to get the file back", gone, StringComparison.Ordinal);
    }
}
