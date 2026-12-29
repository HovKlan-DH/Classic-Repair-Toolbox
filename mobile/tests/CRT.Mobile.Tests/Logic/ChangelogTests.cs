using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Data;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.Logic;

public sealed class ChangelogTests
{
    // The changelog's newest version is the version the app says it is - on About, and in the
    // feedback mail's subject - so neither is bumped without the other.
    [Fact]
    public void The_changelogs_newest_version_is_the_apps_version()
    {
        string changelog = Changelog.ReadEmbedded();

        Assert.NotEmpty(changelog);
        Assert.Equal(AboutViewModel.VersionOf(typeof(Changelog).Assembly), Changelog.TopVersion(changelog));
    }

    [Fact]
    public void The_first_version_is_1_0_0()
    {
        IReadOnlyList<ChangelogLine> lines = Changelog.Read(Changelog.ReadEmbedded());

        Assert.Equal("1.0.0", lines.Last(line => line.Kind == ChangelogLineKind.Version).Version);
        Assert.DoesNotContain(lines, line => line.Text.Contains("How to write a version", StringComparison.Ordinal));
    }

    // As the desktop's About tab shows a version: "Version " before it, only the number bold; the
    // line of dashes under it is the heading's own line, not a line of the changelog.
    [Fact]
    public void A_version_heading_reads_Version_with_the_number_bold()
    {
        ChangelogLine heading = Assert.Single(Changelog.Read("# 1.0.0-alpha.1, 2026-December-11\n---------------------------------\n"));

        Assert.Equal(ChangelogLineKind.Version, heading.Kind);
        Assert.Equal("1.0.0-alpha.1", heading.Version);
        Assert.Equal(
            [new ChangelogSpan("Version "), new ChangelogSpan("1.0.0-alpha.1", Bold: true), new ChangelogSpan(", 2026-December-11")],
            heading.Spans);
    }

    [Fact]
    public void Lists_nest_two_spaces_a_level()
    {
        IReadOnlyList<ChangelogLine> lines = Changelog.Read("- **Application**\n  - Fixed a thing\n    - In detail\n  - Added another\n");

        Assert.Equal([0, 1, 2, 1], lines.Select(line => line.Level));
        Assert.All(lines, line => Assert.Equal(ChangelogLineKind.Item, line.Kind));
        Assert.Equal([new ChangelogSpan("Application", Bold: true)], lines[0].Spans);
    }

    [Fact]
    public void Bold_code_and_links_are_read_in_a_line_and_a_lone_mark_is_only_text()
    {
        Assert.Equal(
            [
                new ChangelogSpan("Added "), new ChangelogSpan("PAL", Code: true), new ChangelogSpan(" for "),
                new ChangelogSpan("4.0.0", Bold: true), new ChangelogSpan(" - read "),
                new ChangelogSpan("the guide", Url: "https://example.com/guide"),
            ],
            Changelog.Spans("Added `PAL` for **4.0.0** - read [the guide](https://example.com/guide)"));

        Assert.Equal([new ChangelogSpan("2 ** 3 and a ` alone")], Changelog.Spans("2 ** 3 and a ` alone"));
    }

    // GitHub's alert, as the desktop's changelog warns of a breaking version: its kind, and its
    // lines as one text.
    [Fact]
    public void An_alert_is_one_note_of_its_kind()
    {
        ChangelogLine note = Assert.Single(Changelog.Read("> [!CAUTION]\n> Due to breaking changes,\n> update **now**.\n"));

        Assert.Equal(ChangelogLineKind.Note, note.Kind);
        Assert.Equal("Caution", note.Alert);
        Assert.Equal("Due to breaking changes, update now.", note.Text);
    }

    // As on GitHub, only a quote's first line can make it an alert; a kind GitHub does not have is
    // a note.
    [Fact]
    public void Only_a_quotes_first_line_makes_it_an_alert_and_a_kind_unknown_is_a_note()
    {
        ChangelogLine plain = Assert.Single(Changelog.Read("> Read this.\n> [!WARNING]\n"));
        ChangelogLine twice = Assert.Single(Changelog.Read("> [!TIP]\n> [!WARNING]\n"));

        Assert.Null(plain.Alert);
        Assert.Equal("Read this. [!WARNING]", plain.Text);
        Assert.Equal("Tip", twice.Alert);
        Assert.Equal("[!WARNING]", twice.Text);
        Assert.Equal("Note", Assert.Single(Changelog.Read("> [!DANGER]\n> Mind it.\n")).Alert);
    }

    [Fact]
    public void A_quotes_empty_lines_add_nothing_and_a_quote_of_only_those_is_no_line()
    {
        Assert.Equal("a b", Assert.Single(Changelog.Read("> a\n>\n> b\n")).Text);
        Assert.Empty(Changelog.Read(">\n>\n"));
    }

    [Fact]
    public void Two_bold_marks_with_nothing_between_are_only_text()
    {
        Assert.Equal([new ChangelogSpan("Fixed a****b.")], Assert.Single(Changelog.Read("Fixed a****b.")).Spans);
    }

    [Fact]
    public void A_changelog_with_no_version_has_none_and_a_line_with_no_link_opens_nothing()
    {
        Assert.Null(Changelog.TopVersion("# Changelog\n\n- Nothing yet.\n"));
        Assert.Null(Assert.Single(Changelog.Read("- No link here.")).Url);
    }

    [Fact]
    public void The_desktops_changelog_reads_whole()
    {
        // Read only: the desktop's changelog is its owner's.
        string path = Path.Combine(ShippedDataTests.RequireData(), "..", "..", "CHANGELOG.md");

        IReadOnlyList<ChangelogLine> lines = Changelog.Read(File.ReadAllText(path));

        Assert.Contains(lines, line => line.Version == "0.1.0");
        Assert.Contains(lines, line => line.Alert == "Caution");
        Assert.Contains(lines, line => line.Url is not null);
        Assert.DoesNotContain(lines, line => line.Text.Contains("**", StringComparison.Ordinal) || line.Text.StartsWith("---", StringComparison.Ordinal));
    }

    // A system the app came to later shows its own versions alone: those newer than the last before it.
    [Theory]
    [InlineData(null, "1.3.0 New 1.2.0 Newer 1.1.0 Old")]
    [InlineData("1.1.0", "1.3.0 New 1.2.0 Newer")]
    [InlineData("1.3.0", "")]
    [InlineData("0.9.0", "1.3.0 New 1.2.0 Newer 1.1.0 Old")]
    public void After_a_version_are_the_newer_ones(string? version, string shown)
    {
        IReadOnlyList<ChangelogLine> lines = Changelog.Read("# 1.3.0, 2027-March-1\n- New\n\n# 1.2.0, 2027-February-1\n- Newer\n\n# 1.1.0, 2026-December-18\n- Old\n");

        Assert.Equal(shown, string.Join(' ', Changelog.After(version, lines).Select(line => line.Version ?? line.Text)));
    }
}
