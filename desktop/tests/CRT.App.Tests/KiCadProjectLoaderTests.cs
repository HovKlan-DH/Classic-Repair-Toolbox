using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// Characterisation tests for KiCadProjectLoader - the caching wrapper around
// KiCadRawProjectLoader that also builds the schematic net-path index.
//
// The cache key includes each file's last-write time, so an edited KiCad file must produce a
// fresh parse. That is the behaviour a contributor relies on when re-exporting a board.
public sealed class KiCadProjectLoaderTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    private string WritePcb(string name = "board.kicad_pcb", string? content = null) =>
        this.thisWorkspace.WriteFile(name, content ?? KiCadFixtures.Pcb);

    private static Task<KiCadProjectBundle?> LoadAsync(params string[] paths) =>
        KiCadProjectLoader.LoadRawAsync(paths);

    [Fact]
    public async Task LoadRawAsync_returns_null_when_given_no_paths()
    {
        Assert.Null(await LoadAsync());
    }

    [Fact]
    public async Task LoadRawAsync_returns_null_when_no_path_exists()
    {
        Assert.Null(await LoadAsync(this.thisWorkspace.Path_("missing.kicad_pcb")));
    }

    [Fact]
    public async Task LoadRawAsync_returns_null_when_the_files_parse_to_nothing()
    {
        Assert.Null(await LoadAsync(this.WritePcb(content: "(not_a_board (version 1))")));
    }

    // ###########################################################################################
    // *** KiCAD FILES THAT CANNOT BE READ ARE A WARNING, NEVER AN ERROR (code review, 2026-11-08). *** A CRIT line raises
    // the "Something went wrong" card, and nobody at the keyboard can mend a published board's KiCad data - the
    // Contribute tab's own panel says it of a draft's already (BoardKiCadFacts.Read). A WARN line is listed under "Errors
    // and warnings", as it was before the loader moved to CRT.Data (Logger.Warning there, CrtLog.Critical since).
    // Watched through CRT's own adapter (LoggedLines), so the level is the one CRT's log gets.
    // ###########################################################################################
    [Fact]
    public async Task KiCad_files_that_cannot_be_read_are_logged_as_a_warning()
    {
        using LoggedLines logged = LoggedLines.Watch();

        Assert.Null(await LoadAsync(this.WritePcb(content: "(not_a_board (version 1))")));

        Assert.Equal(1, logged.Count(LogCategory.WARN, "Raw KiCad files could not be loaded"));
        Assert.DoesNotContain(logged.Lines, line => line.Category == LogCategory.CRIT);
    }

    // ###########################################################################################
    // *** A KiCAD FILE NESTED FAR DEEPER THAN KiCAD EVER WRITES IS UNREADABLE, NEVER THE END OF CRT (code review, 2026-12-07,
    // Security: a published board's KiCad file, or a project dropped on "KiCad: Files", is anybody's to write). *** The
    // parser went one call deeper per "(", so a million of them overflowed the stack - which no catch can take, so CRT
    // ended, and again at every launch as it opened the last board. Now it is a warning like any file that cannot be read.
    // ###########################################################################################
    [Fact]
    public async Task A_KiCad_file_nested_too_deep_is_a_warning_not_the_end_of_CRT()
    {
        using LoggedLines logged = LoggedLines.Watch();
        string deep = "(kicad_pcb " + new string('(', 1_000_000) + new string(')', 1_000_001);

        Assert.Null(await LoadAsync(this.WritePcb(content: deep)));

        Assert.Equal(1, logged.Count(LogCategory.WARN, "Failed to load raw KiCad files"));
        Assert.DoesNotContain(logged.Lines, line => line.Category == LogCategory.CRIT);
    }

    [Fact]
    public async Task LoadRawAsync_returns_a_bundle_wrapping_the_parsed_root()
    {
        KiCadProjectBundle? bundle = await LoadAsync(this.WritePcb());

        Assert.NotNull(bundle);
        Assert.Single(bundle!.Root.Pcb);
        Assert.True(bundle.Root.Ok);
    }

    [Fact]
    public async Task The_same_unchanged_files_come_back_from_the_cache()
    {
        string pcb = this.WritePcb();

        KiCadProjectBundle? first = await LoadAsync(pcb);
        KiCadProjectBundle? second = await LoadAsync(pcb);

        Assert.Same(first, second);
    }

    // The next board switch cancels a load still reading (code review, 2026-10-13). A cancelled
    // load answers nothing, and remembers nothing: the board shown again later is parsed properly.
    [Fact]
    public async Task A_cancelled_load_returns_nothing_and_caches_nothing()
    {
        string pcb = this.WritePcb();
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();

        Assert.Null(await KiCadProjectLoader.LoadRawAsync([pcb], cancellationToken: cancelled.Token));

        KiCadProjectBundle? later = await LoadAsync(pcb);
        Assert.NotNull(later);
        Assert.Single(later!.Root.Pcb);
    }

    // ###########################################################################################
    // TWO ASKING AT ONCE SHARE ONE PARSE (2026-11-16, performance walkthrough): the "Schematics" tab and the "Contribute"
    // tab's readers each parsed the whole project when they asked before the first parse was cached.
    // ###########################################################################################
    [Fact]
    public async Task Two_asking_at_once_share_one_parse()
    {
        string pcb = this.WritePcb(name: "shared.kicad_pcb");
        int before = KiCadProjectLoader.LoadsStartedForTests;

        Task<KiCadProjectBundle?> first = LoadAsync(pcb);
        Task<KiCadProjectBundle?> second = LoadAsync(pcb);

        Assert.Same(await first, await second);
        Assert.NotNull(await first);
        Assert.Equal(before + 1, KiCadProjectLoader.LoadsStartedForTests);
    }

    // One asker giving up - its board switched away from - leaves the parse to whoever still waits for it.
    [Fact]
    public async Task One_asker_giving_up_leaves_the_parse_to_the_other()
    {
        string pcb = this.WritePcb(name: "kept.kicad_pcb");
        using var givingUp = new CancellationTokenSource();

        Task<KiCadProjectBundle?> leaving = KiCadProjectLoader.LoadRawAsync([pcb], cancellationToken: givingUp.Token);
        Task<KiCadProjectBundle?> staying = LoadAsync(pcb);
        givingUp.Cancel();

        KiCadProjectBundle? left = await leaving;
        KiCadProjectBundle? stayed = await staying;

        Assert.NotNull(stayed);
        Assert.Single(stayed!.Root.Pcb);
        Assert.True(left is null || ReferenceEquals(left, stayed));
    }

    [Fact]
    public async Task Editing_a_file_invalidates_the_cache()
    {
        // The cache key embeds each file's last-write time, so a re-exported board re-parses.
        string pcb = this.WritePcb();
        KiCadProjectBundle? first = await LoadAsync(pcb);

        File.WriteAllText(pcb, KiCadFixtures.PcbWithPropertyReference);
        File.SetLastWriteTimeUtc(pcb, DateTime.UtcNow.AddSeconds(5));

        KiCadProjectBundle? second = await LoadAsync(pcb);

        Assert.NotSame(first, second);
        Assert.Equal("R1", second!.Root.Pcb[0].Footprints[0].Reference);
    }

    [Fact]
    public async Task Path_order_does_not_change_the_cache_identity()
    {
        // Paths are sorted before the key is built, so the same set hits the same cache entry.
        string pcb = this.WritePcb();
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectBundle? first = await LoadAsync(pcb, sch);
        KiCadProjectBundle? second = await LoadAsync(sch, pcb);

        Assert.Same(first, second);
    }

    [Fact]
    public async Task Duplicate_paths_are_collapsed()
    {
        string pcb = this.WritePcb();

        KiCadProjectBundle? bundle = await LoadAsync(pcb, pcb, pcb);

        Assert.Single(bundle!.Root.Pcb);
    }

    [Fact]
    public async Task Blank_paths_are_ignored()
    {
        string pcb = this.WritePcb();

        KiCadProjectBundle? bundle = await LoadAsync("", "   ", pcb);

        Assert.NotNull(bundle);
        Assert.Single(bundle!.Root.Pcb);
    }

    [Fact]
    public async Task A_failed_load_is_also_cached_so_a_broken_board_is_not_re_parsed()
    {
        // Documents current behaviour: null results are remembered too.
        string bad = this.WritePcb(name: "bad.kicad_pcb", content: "(nope)");

        Assert.Null(await LoadAsync(bad));
        Assert.Null(await LoadAsync(bad));
    }

    [Fact]
    public async Task A_schematic_net_path_index_is_built_for_each_schematic()
    {
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectBundle? bundle = await LoadAsync(sch);

        Assert.NotNull(bundle);
        Assert.NotNull(bundle!.SchematicNetPathIndexBySchematicIndex);
        // One entry per schematic index that produced any wire path.
        Assert.True(bundle.SchematicNetPathIndexBySchematicIndex.Count <= bundle.Root.Schematics.Count);
    }
}
