using System.Text.RegularExpressions;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// KiCad NET NAMES, as the desktop CRT reads them.
//
// Normalize is its KiCadRawProjectLoader.NormalizeNetName: a hierarchical name's last part,
// "/I{slash}O/Serial Bus/CNT" -> "CNT". Nets are matched by that, without regard to capitals -
// on the board, on the sheets, and between the two.
//
// Readable is its KiCadNetNames.Readable - how a name is shown: KiCad's overbar "~{RESET}" is
// "/RESET" (the owner's decision, 2026-11-17: "use "/" everywhere"), a "{slash}" inside a name
// is "/", and "~" alone - KiCad's "no name" - is nothing.
// ###########################################################################################
internal static partial class NetNames
{
    public static string Normalize(string? name)
    {
        string trimmed = name?.Trim() ?? string.Empty;
        int slash = trimmed.LastIndexOf('/');

        return slash >= 0 ? trimmed[(slash + 1)..] : trimmed;
    }

    public static string Readable(string? name)
    {
        string trimmed = name?.Trim() ?? string.Empty;

        return trimmed == "~"
            ? string.Empty
            : NetNames.Overbar().Replace(trimmed.Replace("{slash}", "/", StringComparison.Ordinal), match => "/" + match.Groups[1].Value);
    }

    [GeneratedRegex(@"~\{([^}]*)\}")]
    private static partial Regex Overbar();
}
