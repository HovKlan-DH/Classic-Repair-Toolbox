using System.Globalization;
using CRT.Mobile.Data;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// THE COLOURS A REGION'S BUTTON IS FILLED WITH WHEN CHOSEN, as the desktop CRT's region buttons
// (owner request, 2026-12-11: the desktop's colours for everything). Mirrors the desktop's
//
//   RegionColors.Of and ContrastText (CRT.Data) - a region the board gives colours of its own
//     ("regionColors"): its background, and its text or the one that reads best on it;
//   RegionChoice.ColorsOf and OwnNumberOf (CRT.App) - else PAL's or NTSC's, else one of four in
//     turn by its place among the board's other regions;
//   App.axaml's Schematics_Region_PAL/NTSC/Own1..4 - those colours, the same in both themes.
//
// The desktop lets a person change PAL's and NTSC's in its Configuration tab; the phone has no
// such setting, so it keeps the defaults.
// ###########################################################################################
public static class RegionColours
{
    private const string Black = "#000000";
    private const string White = "#FFFFFF";

    private static readonly (string Background, string Text) Pal = ("#BC5454", White);
    private static readonly (string Background, string Text) Ntsc = ("#CBD6E5", Black);

    private static readonly (string Background, string Text)[] Own =
    [
        ("#2C8453", White),
        ("#7E57C2", White),
        ("#E0912F", Black),
        ("#3A7CA5", White),
    ];

    // "#RRGGBB" for the region's background and its text.
    public static (string Background, string Text) Of(BoardFile board, IReadOnlyList<string> regions, string region)
    {
        string wanted = region.Trim();

        if (regions.Contains(wanted, StringComparer.OrdinalIgnoreCase) &&
            board.RegionColors.FirstOrDefault(row => string.Equals(row.Region.Trim(), wanted, StringComparison.OrdinalIgnoreCase)) is { } row &&
            RegionColours.Normalised(row.Background) is { } background)
        {
            return (background, RegionColours.Normalised(row.Text) ?? RegionColours.ContrastText(background));
        }

        if (string.Equals(wanted, ComponentContent.Pal, StringComparison.OrdinalIgnoreCase))
            return RegionColours.Pal;

        if (string.Equals(wanted, ComponentContent.Ntsc, StringComparison.OrdinalIgnoreCase))
            return RegionColours.Ntsc;

        List<string> own = regions.Where(each =>
            !string.Equals(each, ComponentContent.Pal, StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(each, ComponentContent.Ntsc, StringComparison.OrdinalIgnoreCase)).ToList();
        int at = own.FindIndex(each => string.Equals(each, wanted, StringComparison.OrdinalIgnoreCase));

        return RegionColours.Own[Math.Max(at, 0) % RegionColours.Own.Length];
    }

    // "#RRGGBB" in capitals - null for anything else, which the desktop never draws either.
    private static string? Normalised(string text)
    {
        string trimmed = text.Trim();

        return trimmed.Length == 7 && trimmed[0] == '#' && trimmed.Skip(1).All(char.IsAsciiHexDigit)
            ? trimmed.ToUpperInvariant()
            : null;
    }

    // Black or white, whichever has the higher contrast ratio on the background (WCAG 2's).
    private static string ContrastText(string background)
    {
        double luminance = RegionColours.Luminance(background);

        return 1.05 / (luminance + 0.05) > (luminance + 0.05) / 0.05 ? White : Black;
    }

    // WCAG 2's relative luminance of "#RRGGBB", 0 (black) to 1 (white).
    private static double Luminance(string color)
    {
        static double Channel(string hex)
        {
            double value = byte.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;

            return value <= 0.03928 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4);
        }

        return (0.2126 * Channel(color[1..3])) + (0.7152 * Channel(color[3..5])) + (0.0722 * Channel(color[5..7]));
    }
}
