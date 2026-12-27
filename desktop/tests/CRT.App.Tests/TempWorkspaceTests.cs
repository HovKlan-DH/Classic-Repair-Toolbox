namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// TempWorkspace's real path (TempWorkspace.RealPathOf, behind RealTempPath): every link along a path followed, as realpath(3)
// follows them - a Mac's temporary folder is under /var, a link to /private/var, and the classes that resolve links hand a
// workspace's paths back so (2026-12-09). A link INSIDE a link's target is followed too (code review, 2026-12-10: one pass over
// the path as written left it, so the paths compared with RealPathResolver's still differed). Built here from links of the test's
// own, under a workspace.
// ###########################################################################################
public sealed class TempWorkspaceTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    // A link to a folder, made where the platform lets a test make one - Windows needs Developer Mode or an administrator.
    private void Link(string name, string target)
    {
        try
        {
            Directory.CreateSymbolicLink(Path.Combine(this.thisWorkspace.Root, name), target);
        }
        catch (Exception e) when (e is UnauthorizedAccessException or IOException)
        {
            Assert.Skip("This account may not make a link: " + e.Message);
        }
    }

    // x -> a/b, a -> c: x/tmp is c/b/tmp, though "a" is a link only once "x" has been followed.
    [Fact]
    public void A_link_inside_a_links_target_is_followed_too()
    {
        string real = Directory.CreateDirectory(Path.Combine(this.thisWorkspace.Root, "c", "b", "tmp")).FullName;
        this.Link("a", Path.Combine(this.thisWorkspace.Root, "c"));
        this.Link("x", Path.Combine(this.thisWorkspace.Root, "a", "b"));

        Assert.Equal(real, TempWorkspace.RealPathOf(Path.Combine(this.thisWorkspace.Root, "x", "tmp")));
    }

    // A link's target as written is relative to the folder holding the link.
    [Fact]
    public void A_relative_target_is_read_from_the_folder_holding_the_link()
    {
        string real = Directory.CreateDirectory(Path.Combine(this.thisWorkspace.Root, "c", "b", "tmp")).FullName;
        this.Link("y", Path.Combine("c", "b"));

        Assert.Equal(real, TempWorkspace.RealPathOf(Path.Combine(this.thisWorkspace.Root, "y", "tmp")));
    }

    // A path with no link along it is that very path, and a part of it that does not exist yet is kept as written.
    [Fact]
    public void A_path_with_no_link_is_itself_and_its_missing_end_is_kept()
    {
        string real = Directory.CreateDirectory(Path.Combine(this.thisWorkspace.Root, "c")).FullName;

        Assert.Equal(real, TempWorkspace.RealPathOf(real));
        Assert.Equal(Path.Combine(real, "not yet"), TempWorkspace.RealPathOf(Path.Combine(real, "not yet")));
    }

    // Links going round in a circle end in an IOException - as realpath's ELOOP - never a loop for ever; RealTempPath, which
    // must never fail a test's set-up, falls back to the temporary folder as given then.
    [Fact]
    public void Links_in_a_circle_end_in_an_IOException()
    {
        this.Link("p", Path.Combine(this.thisWorkspace.Root, "q"));
        this.Link("q", Path.Combine(this.thisWorkspace.Root, "p"));

        Assert.ThrowsAny<IOException>(() => TempWorkspace.RealPathOf(Path.Combine(this.thisWorkspace.Root, "p", "tmp")));
    }
}
