using System.Text;
using System.Text.RegularExpressions;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// THE APP'S CHANGELOG, AS THE ABOUT PAGE SHOWS IT (owner request, 2026-12-11: "create a
// CHANGELOG.md file in its root folder ... Use same semantic schema as the CRT application ...
// Then show this changelog under "About""). The repository's CHANGELOG.md, embedded as it is when
// the app is built (CRT.Mobile.csproj), read here into lines, drawn by ChangelogView.
//
// Only what the desktop CRT's CHANGELOG.md is written with, and so this one: a version heading
// ("# 1.0.0-alpha.1, 2026-December-11") with a line of dashes under it, lists nested two spaces a
// level, GitHub's alerts ("> [!CAUTION]" and the lines after it), and in a line **bold**, `code`
// and [a link](https://...) - and an HTML comment, left out, as GitHub leaves it out (the
// file's own note on how to write a version). A version's heading is shown as the desktop's About tab shows it -
// "Version 1.0.0-alpha.1, 2026-December-11", the number bold (its ChangelogVersionHeadings).
// The desktop reads the whole of GitHub's Markdown (its GitHubMarkdown); this app shares no
// code with it, so it reads what a changelog needs and shows anything else as plain text.
// ###########################################################################################
public static partial class Changelog
{
    // The name CRT.Mobile.csproj gives the embedded CHANGELOG.md.
    public const string ResourceName = "CRT.Mobile.CHANGELOG.md";

    public const string VersionWord = "Version ";

    // GitHub's five alerts, each in its own colour (Changelog_Alert_<kind> in Themes/Resources.axaml).
    public static readonly IReadOnlyList<string> AlertKinds = ["Note", "Tip", "Important", "Warning", "Caution"];

    // "1.0.0-alpha.1, 2026-December-11" - the number, then the rest.
    [GeneratedRegex(@"^(\d+\.\d+\.\d+[^,\s]*)(, .+)$", RegexOptions.CultureInvariant)]
    private static partial Regex VersionAndDate();

    // "[!CAUTION]" - an alert's first line.
    [GeneratedRegex(@"^\[!(\w+)\]$", RegexOptions.CultureInvariant)]
    private static partial Regex AlertMarker();

    // A list's item: its indent, then "- " or "* ".
    [GeneratedRegex(@"^( *)[-*] (.*)$", RegexOptions.CultureInvariant)]
    private static partial Regex ListItem();

    // "-----" or "=====" - the line under a version's heading; the heading's own line is the divider.
    [GeneratedRegex(@"^ *(-{3,}|={3,}) *$", RegexOptions.CultureInvariant)]
    private static partial Regex Rule();

    // [the words](the address)
    [GeneratedRegex(@"^\[([^\]]+)\]\(([^)\s]+)\)", RegexOptions.CultureInvariant)]
    private static partial Regex Link();

    // The CHANGELOG.md this build carries; empty if it carries none, which the build never makes.
    public static string ReadEmbedded()
    {
        using Stream? stream = typeof(Changelog).Assembly.GetManifestResourceStream(Changelog.ResourceName);

        if (stream is null)
            return string.Empty;

        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    // The version of the changelog's first heading - the version the app is - or null.
    public static string? TopVersion(string markdown) =>
        Changelog.Read(markdown).FirstOrDefault(line => line.Kind == ChangelogLineKind.Version)?.Version;

    // The versions newer than `version` - every one when it is null, or not there. The newest is first.
    public static IReadOnlyList<ChangelogLine> After(string? version, IReadOnlyList<ChangelogLine> lines) =>
        version is null ? lines : lines.TakeWhile(line => line.Version != version).ToList();

    public static IReadOnlyList<ChangelogLine> Read(string markdown)
    {
        var lines = new List<ChangelogLine>();
        string? alert = null;
        var quote = new List<string>();

        void EndQuote()
        {
            if (alert is null && quote.Count == 0)
                return;

            lines.Add(new ChangelogLine(ChangelogLineKind.Note, 0, Changelog.Spans(string.Join(' ', quote)), alert));
            alert = null;
            quote.Clear();
        }

        bool inComment = false;

        foreach (string raw in markdown.Replace("\r\n", "\n").Split('\n'))
        {
            string line = raw.TrimEnd();

            // <!-- ... --> - the file's note on how to write a version, shown nowhere.
            if (inComment || line.TrimStart().StartsWith("<!--", StringComparison.Ordinal))
            {
                inComment = !line.Contains("-->", StringComparison.Ordinal);
                continue;
            }

            if (line.StartsWith('>'))
            {
                string inner = line[1..].Trim();

                if (quote.Count == 0 && alert is null && AlertMarker().Match(inner) is { Success: true } marker)
                    alert = Changelog.AlertKinds.FirstOrDefault(kind => kind.Equals(marker.Groups[1].Value, StringComparison.OrdinalIgnoreCase)) ?? "Note";
                else if (inner.Length > 0)
                    quote.Add(inner);

                continue;
            }

            EndQuote();

            if (line.Length == 0 || Rule().IsMatch(line))
                continue;

            if (line.StartsWith('#'))
            {
                string heading = line.TrimStart('#').Trim();
                Match version = VersionAndDate().Match(heading);

                lines.Add(version.Success
                    ? new ChangelogLine(ChangelogLineKind.Version, 0,
                        [new ChangelogSpan(Changelog.VersionWord), new ChangelogSpan(version.Groups[1].Value, Bold: true), new ChangelogSpan(version.Groups[2].Value)])
                    { Version = version.Groups[1].Value }
                    : new ChangelogLine(ChangelogLineKind.Heading, 0, Changelog.Spans(heading)));
                continue;
            }

            if (ListItem().Match(line) is { Success: true } item)
            {
                lines.Add(new ChangelogLine(ChangelogLineKind.Item, item.Groups[1].Length / 2, Changelog.Spans(item.Groups[2].Value.Trim())));
                continue;
            }

            lines.Add(new ChangelogLine(ChangelogLineKind.Text, 0, Changelog.Spans(line.Trim())));
        }

        EndQuote();
        return lines;
    }

    // A line's words: **bold**, `code` and [a link](address); a mark with no end is only text.
    internal static IReadOnlyList<ChangelogSpan> Spans(string text)
    {
        var spans = new List<ChangelogSpan>();
        var plain = new StringBuilder();
        bool bold = false;

        void Flush()
        {
            if (plain.Length > 0)
                spans.Add(new ChangelogSpan(plain.ToString(), bold));

            plain.Clear();
        }

        for (int i = 0; i < text.Length;)
        {
            if (text.AsSpan(i).StartsWith("**") && (bold || text.IndexOf("**", i + 2, StringComparison.Ordinal) > i + 2))
            {
                Flush();
                bold = !bold;
                i += 2;
            }
            else if (text[i] == '`' && text.IndexOf('`', i + 1) is int end and > 0)
            {
                Flush();
                spans.Add(new ChangelogSpan(text[(i + 1)..end], bold, Code: true));
                i = end + 1;
            }
            else if (text[i] == '[' && Link().Match(text[i..]) is { Success: true } link)
            {
                Flush();
                spans.Add(new ChangelogSpan(link.Groups[1].Value, bold, Url: link.Groups[2].Value));
                i += link.Length;
            }
            else
            {
                plain.Append(text[i]);
                i++;
            }
        }

        Flush();
        return spans;
    }
}

public enum ChangelogLineKind
{
    Version,
    Heading,
    Item,
    Text,
    Note,
}

// One line of the changelog: a list item's Level is how deep it is nested (0 at the left); a
// Note's Alert is GitHub's kind ("Caution"), or null for a plain quote.
public sealed record ChangelogLine(ChangelogLineKind Kind, int Level, IReadOnlyList<ChangelogSpan> Spans, string? Alert = null)
{
    // A version heading's number.
    public string? Version { get; init; }

    public string Text => string.Concat(this.Spans.Select(span => span.Text));

    // The address a tap on the line opens: its first link's (a changelog line has one at most).
    public string? Url => this.Spans.FirstOrDefault(span => span.Url is not null)?.Url;
}

public sealed record ChangelogSpan(string Text, bool Bold = false, bool Code = false, string? Url = null);
