using System.Text;
using System.Text.RegularExpressions;

namespace CRT.Mobile.Logic;

// One licence the About page shows: what it covers, which licence it is, and where its text is
// in the app.
public sealed record Licence(string Name, string Kind, string ResourceName)
{
    public string Text => Licences.Read(this.ResourceName);
}

// ###########################################################################################
// THE LICENCES THE APP SHOWS (About > Licences, owner request, 2026-12-11): its own - the GNU GPL
// v3 with the app store permission, the repository's LICENSE - and each third-party component
// it ships with, whose licence asks for its notice to go with every copy. Embedded, so they
// show without a connection: the components' own files, put together in Licences/ (each file's
// header says what it covers and from which version), and listed in THIRD-PARTY-NOTICES.md.
//
// A package added or upgraded changes its text here with it - LicencesTests fails for a
// package in Directory.Packages.props that is neither shown nor said not to ship.
// ###########################################################################################
public static partial class Licences
{
    public static IReadOnlyList<Licence> All { get; } = Licences.On(DeviceWords.Here);

    // The app's own under its name on that device, and what the app is built with there.
    public static IReadOnlyList<Licence> On(DeviceWords device) =>
    [
        new(device.AppName, "GNU GPL v3, with an app store permission", "CRT.Mobile.LICENSE"),
        new("Avalonia", "MIT", "CRT.Mobile.Licences.Avalonia.txt"),
        new("Inter (the font)", "SIL Open Font License 1.1", "CRT.Mobile.Licences.Inter.txt"),
        new("CommunityToolkit.Mvvm", "MIT", "CRT.Mobile.Licences.CommunityToolkit.Mvvm.txt"),
        new("SkiaSharp and HarfBuzzSharp", "MIT, and the notices of Skia, HarfBuzz and what they use", "CRT.Mobile.Licences.SkiaSharp.txt"),
        new(".NET", "MIT, and the notices of what it uses", "CRT.Mobile.Licences.DotNet.txt"),
        .. device == DeviceWords.Android ? Licences.AndroidOnly : Licences.AppleOnly,
    ];

    private static IEnumerable<Licence> AppleOnly =>
    [
        new(".NET for iOS", "MIT", "CRT.Mobile.Licences.DotNetIos.txt"),
    ];

    private static IEnumerable<Licence> AndroidOnly =>
    [
        new(".NET for Android", "MIT, and the notices of what it uses", "CRT.Mobile.Licences.DotNetAndroid.txt"),
        new("AndroidX and Kotlin", "Apache License 2.0, and MIT", "CRT.Mobile.Licences.AndroidX.txt"),
    ];

    // The text this build carries; empty if it carries none, which the build never makes.
    public static string Read(string resourceName)
    {
        using Stream? stream = typeof(Licences).Assembly.GetManifestResourceStream(resourceName);

        if (stream is null)
            return string.Empty;

        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    // A licence's text as paragraphs the phone wraps to its own width. Licence texts break their
    // lines at about 80 characters, which on a phone leaves every other line a stub: the lines
    // of a paragraph are joined. A list item, a copyright line or an address starts a line of
    // its own; a rule of dashes only parts paragraphs. Notices copied from source code lose their
    // comment marks - "// ..." and "# ...", and the " * " before each line of a /* comment */,
    // which would otherwise read as a list, one hard-wrapped line each.
    public static IReadOnlyList<string> Paragraphs(string text)
    {
        var paragraphs = new List<string>();
        var current = new StringBuilder();
        bool inComment = false;

        foreach (string raw in text.ReplaceLineEndings("\n").Split('\n'))
        {
            string line = raw.Trim();
            bool opens = line.StartsWith("/*", StringComparison.Ordinal);
            bool closes = line.EndsWith("*/", StringComparison.Ordinal);

            line = (opens || inComment ? Licences.CommentStars() : Licences.CommentMark()).Replace(line, string.Empty).Trim();
            inComment = (inComment || opens) && !closes;

            if (line.Length == 0 || Licences.Rule().IsMatch(line))
            {
                Flush();
                continue;
            }

            if (current.Length > 0 && Licences.StartsLine().IsMatch(line))
                current.Append('\n');
            else if (current.Length > 0)
                current.Append(' ');

            current.Append(line);
        }

        Flush();
        return paragraphs;

        void Flush()
        {
            if (current.Length > 0)
                paragraphs.Add(current.ToString());

            current.Clear();
        }
    }

    // "-----", "=====", "*****" - a line drawn to part one part of a text from the next.
    [GeneratedRegex(@"^[-=_*#~]{3,}$", RegexOptions.CultureInvariant)]
    private static partial Regex Rule();

    // "//" or "#" before a line - not "#1" or "#define".
    [GeneratedRegex(@"^(//+|#+)(\s|$)", RegexOptions.CultureInvariant)]
    private static partial Regex CommentMark();

    // In a /* comment */: "/*" or "*" before a line, "*/" after it.
    [GeneratedRegex(@"^/?\*+(\s|$)|\s*\*+/$", RegexOptions.CultureInvariant)]
    private static partial Regex CommentStars();

    // "- item", "* item", "1. item", "2) item", "(a) item", "a) item", "Copyright (c) ...",
    // "Copyright 2020 ...", "(c) ...", "© ...", "https://..." - not a hard-wrapped line that
    // happens to begin with a short word and a full stop ("Inc. and ...") or with the word
    // copyright ("COPYRIGHT HOLDERS BE LIABLE").
    [GeneratedRegex(@"^([-*•]\s|[0-9]{1,3}[.)]\s|\([0-9a-zA-Z]{1,4}\)\s|[a-z]\)\s|copyright\s*(\(c\)|©|[0-9])|\(c\)|©|https?://)", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase)]
    private static partial Regex StartsLine();
}
