using System.Globalization;
using CRT.Mobile.Data;

namespace CRT.Mobile.Logic;

// One pin as the component panel lists it: what the board calls it, which way its signal goes,
// what an oscilloscope should read on it, and where its first baseline is among the component's
// images (ComponentContent.ImagesOf) - -1 for none.
public sealed record PinLine(string Pin, string Name, string Direction, string Reading, int FirstImage)
{
    public bool HasImage => this.FirstImage >= 0;
}

// One replacement part: "8500 - Drop-in replacement", and its note.
public sealed record ReplacementLine(string Title, string Note);

// ###########################################################################################
// WHAT THE BOARD SAYS ABOUT ONE COMPONENT, IN ONE REGION - the rules of the desktop CRT's
// component popup, so both show the same rows:
//
//   ComponentPopupContent (CRT.App/Handlers/Data) - TitleOf, CategoryLine, PinsOf, ReadingOf,
//       ReplacementsOf, FilesOf, LinksOf
//   ComponentPaneEdits (CRT.Data) - InScope, InRegion, PinOrder
//   ComponentVocabulary (CRT.Data) - PinNumberOf, IsSamePin
//   ComponentImageQueries (CRT.App/Handlers/Data) - PickComponentEntry, BuildImageLabel, and
//       which images show
//   BoardRegions.Of and ScopeMeasurementFiles (CRT.Data) - RegionsOf, MeasuringNotesOf
//
// One difference, for the phone: PinsOf also lists a pin that only a baseline names, since the
// pin list is where this app's baselines are opened from.
// ###########################################################################################
public static class ComponentContent
{
    public const string Pal = "PAL";

    public const string Ntsc = "NTSC";

    // The board-file category that says how a board's baselines were measured.
    public const string ScopeMeasurements = "Scope measurements";

    // The most regions a board shows, as the desktop CRT.
    private const int MostRegions = 6;

    // ###########################################################################################
    // The regions the board comes in: its own list when it has one; else PAL and NTSC when any of
    // its rows says either; else none.
    // ###########################################################################################
    public static IReadOnlyList<string> RegionsOf(BoardFile board)
    {
        List<string> listed = [];

        foreach (string name in board.Regions)
        {
            string trimmed = name.Trim();

            if (trimmed.Length > 0 && !listed.Contains(trimmed, StringComparer.OrdinalIgnoreCase))
                listed.Add(trimmed);
        }

        if (listed.Count > 0)
            return listed.Take(ComponentContent.MostRegions).ToList();

        IEnumerable<string> rowRegions = board.Components.Select(row => row.Region)
            .Concat(board.ComponentImages.Select(row => row.Region))
            .Concat(board.ScopeBaselines.Select(row => row.Region))
            .Concat(board.ComponentPins.Select(row => row.Region))
            .Concat(board.ComponentReplacements.Select(row => row.Region))
            .Concat(board.ComponentFiles.Select(row => row.Region))
            .Concat(board.ComponentLinks.Select(row => row.Region))
            .Concat(board.BoardFiles.Select(row => row.Region))
            .Concat(board.BoardLinks.Select(row => row.Region));

        return rowRegions.Any(region => ComponentContent.SameText(region, ComponentContent.Pal) || ComponentContent.SameText(region, ComponentContent.Ntsc))
            ? [ComponentContent.Pal, ComponentContent.Ntsc]
            : [];
    }

    // The component's row for the region: the region's own, else the one for every region, else
    // the first - null when the board has none.
    public static ComponentRow? RowOf(BoardFile board, string label, string region)
    {
        List<ComponentRow> rows = board.Components.Where(row => ComponentContent.SameLabel(row.BoardLabel, label)).ToList();

        return rows.FirstOrDefault(row => ComponentContent.SameText(row.Region, region))
            ?? rows.FirstOrDefault(row => row.Region.Trim().Length == 0)
            ?? rows.FirstOrDefault();
    }

    // "U7 | CPU | 6510" - what is filled of label, friendly name and technical name or value.
    public static string TitleOf(string label, ComponentRow? row) =>
        ComponentContent.Joined(" | ", label, row?.FriendlyName, row?.TechnicalNameOrValue);

    // "IC | 6510 | DIP-40" - what is filled of category, part number and package.
    public static string CategoryLine(ComponentRow? row) =>
        ComponentContent.Joined(" | ", row?.Category, row?.PartNumber, row?.Package);

    // ###########################################################################################
    // The component's images in the region that have a picture: its pictures first, then its
    // baselines, each in the board's order - as the desktop CRT's gallery.
    // ###########################################################################################
    public static List<ComponentImageRow> ImagesOf(BoardFile board, string label, string region) =>
        board.ComponentImages.Concat(board.ScopeBaselines)
            .Where(image => image.File.Trim().Length > 0 && ComponentContent.InScope(image.BoardLabel, image.Region, label, region))
            .ToList();

    // A baseline names a pin; a picture does not.
    public static bool IsBaseline(ComponentImageRow image) => image.Pin.Trim().Length > 0;

    // What an image is called: "Pin 2" for a baseline, else its name.
    public static string ImageLabel(ComponentImageRow image) =>
        ComponentContent.IsBaseline(image) ? $"Pin {image.Pin.Trim()}" : image.Name.Trim();

    // The same with a baseline's signal: "Pin 2 - A0" - under its thumbnail, and over it in the
    // image viewer.
    public static string ImageHeading(ComponentImageRow image)
    {
        string label = ComponentContent.ImageLabel(image);
        string name = image.Name.Trim();

        return ComponentContent.IsBaseline(image) && name.Length > 0 ? $"{label} - {name}" : label;
    }

    // ###########################################################################################
    // The component's pins in the region, in number order: each pin the board lists, and each pin
    // only a baseline names - with what its baselines say the scope reads, and where in `images`
    // the first of them is.
    // ###########################################################################################
    public static List<PinLine> PinsOf(BoardFile board, string label, string region, IReadOnlyList<ComponentImageRow> images)
    {
        List<ComponentImageRow> baselines = images.Where(ComponentContent.IsBaseline).ToList();
        var lines = new List<(string Pin, string Name, string Direction, string SortAs)>();

        foreach (ComponentPinRow pin in board.ComponentPins.Where(pin => ComponentContent.InScope(pin.BoardLabel, pin.Region, label, region)))
            lines.Add((pin.Pin.Trim(), pin.Name.Trim(), pin.Direction.Trim(), pin.Pin.Trim()));

        // A pin only a baseline names is the phone's own line, which the desktop never lists: it
        // keeps what the baseline says beside the number ("2 [64K]"), but sorts by the number -
        // as a name, it came after every numbered pin (2026-12-11).
        foreach (ComponentImageRow baseline in baselines)
        {
            string pin = baseline.Pin.Trim();

            if (!lines.Any(line => ComponentContent.IsSamePin(line.Pin, pin)))
                lines.Add((pin, baseline.Name.Trim(), string.Empty, ComponentContent.PinNumberOf(pin)?.ToString(CultureInfo.InvariantCulture) ?? pin));
        }

        return lines
            .OrderBy(line => line.SortAs, ComponentContent.PinOrder)
            .Select(line => new PinLine(
                line.Pin,
                line.Name,
                line.Direction,
                ComponentContent.ReadingOf(baselines, line.Pin),
                ComponentContent.FirstImageOf(images, line.Pin)))
            .ToList();
    }

    // ###########################################################################################
    // What the scope should read on `pin`: its baselines' expected reading. Readings that differ
    // are each a line, with what the baseline's pin says beside its number ("Pulsing [64K]"),
    // unless a baseline of the plain pin reads it too. "" for none.
    // ###########################################################################################
    public static string ReadingOf(IEnumerable<ComponentImageRow> baselines, string pin)
    {
        List<IGrouping<string, ComponentImageRow>> readings = baselines
            .Where(baseline => ComponentContent.IsSamePin(baseline.Pin, pin) && baseline.ExpectedOscilloscopeReading.Trim().Length > 0)
            .GroupBy(baseline => baseline.ExpectedOscilloscopeReading.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (readings.Count <= 1)
            return readings.FirstOrDefault()?.Key ?? string.Empty;

        return string.Join(
            "\n",
            readings.Select(reading =>
            {
                List<string> asides = reading.Select(baseline => ComponentContent.BesideItsNumber(baseline.Pin)).ToList();

                return asides.Any(aside => aside.Length == 0)
                    ? reading.Key
                    : $"{reading.Key} {string.Join(" ", asides.Distinct(StringComparer.OrdinalIgnoreCase))}";
            }));
    }

    public static List<ReplacementLine> ReplacementsOf(BoardFile board, string label, string region) =>
        board.ComponentReplacements
            .Where(row => ComponentContent.InScope(row.BoardLabel, row.Region, label, region))
            .Select(row => new ReplacementLine(ComponentContent.Joined(" - ", row.PartNumber, row.Kind), row.Note.Trim()))
            .Where(row => row.Title.Length > 0 || row.Note.Length > 0)
            .ToList();

    public static List<ComponentFileRow> FilesOf(BoardFile board, string label, string region) =>
        board.ComponentFiles
            .Where(row => row.File.Trim().Length > 0 && ComponentContent.InScope(row.BoardLabel, row.Region, label, region))
            .ToList();

    public static List<ComponentLinkRow> LinksOf(BoardFile board, string label, string region) =>
        board.ComponentLinks
            .Where(row => row.Url.Trim().Length > 0 && ComponentContent.InScope(row.BoardLabel, row.Region, label, region))
            .ToList();

    // The board's files saying how its baselines were measured, in the region.
    public static List<BoardFileRow> MeasuringNotesOf(BoardFile board, string region) =>
        board.BoardFiles
            .Where(row => ComponentContent.SameText(row.Category, ComponentContent.ScopeMeasurements) &&
                          row.File.Trim().Length > 0 &&
                          ComponentContent.InRegion(row.Region, region))
            .ToList();

    // A row of the component `label` as shown in `region`: its label in any capitals, and a region
    // that is blank (every region) or the same.
    public static bool InScope(string rowLabel, string rowRegion, string label, string region) =>
        ComponentContent.SameLabel(rowLabel, label) && ComponentContent.InRegion(rowRegion, region);

    public static bool InRegion(string rowRegion, string region) =>
        rowRegion.Trim().Length == 0 || ComponentContent.SameText(rowRegion, region);

    // ###########################################################################################
    // The number a pin's text starts with - "2 [64K]" is pin 2 - or null for one that starts with
    // none ("A1", blank). Digits running straight on into a letter are a name: "12V" is no pin 12,
    // and "1A" no pin 1.
    // ###########################################################################################
    public static int? PinNumberOf(string pin)
    {
        string text = pin.Trim();
        int digits = text.TakeWhile(char.IsAsciiDigit).Count();

        return digits is > 0 and < 6 && (digits == text.Length || !char.IsLetterOrDigit(text[digits]))
            ? int.Parse(text[..digits], NumberStyles.None, CultureInfo.InvariantCulture)
            : null;
    }

    // Whether two pins' texts name one pin: the same words, capitals aside, or the same number.
    public static bool IsSamePin(string first, string second)
    {
        string one = first.Trim();
        string other = second.Trim();

        if (one.Length == 0 || other.Length == 0)
            return false;

        return string.Equals(one, other, StringComparison.OrdinalIgnoreCase) ||
               (ComponentContent.PinNumberOf(one) is int number && ComponentContent.PinNumberOf(other) == number);
    }

    // Pins in the order of their numbers: "2" before "10", a number before a name ("A1"), names by
    // their letters - a pin with no text last.
    public static IComparer<string> PinOrder { get; } = Comparer<string>.Create(ComponentContent.ComparePins);

    private static int ComparePins(string? first, string? second)
    {
        string a = first?.Trim() ?? string.Empty;
        string b = second?.Trim() ?? string.Empty;

        if (a.Length == 0 || b.Length == 0)
            return (a.Length == 0).CompareTo(b.Length == 0);

        bool aNumber = int.TryParse(a, NumberStyles.None, CultureInfo.InvariantCulture, out int aValue);
        bool bNumber = int.TryParse(b, NumberStyles.None, CultureInfo.InvariantCulture, out int bValue);

        if (aNumber && bNumber)
            return aValue.CompareTo(bValue);

        if (aNumber != bNumber)
            return aNumber ? -1 : 1;

        return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
    }

    private static int FirstImageOf(IReadOnlyList<ComponentImageRow> images, string pin)
    {
        for (int index = 0; index < images.Count; index++)
        {
            if (ComponentContent.IsSamePin(images[index].Pin, pin))
                return index;
        }

        return -1;
    }

    // What a pin's text says beside its number - "[64K]" of "2 [64K]" - "" for a pin that is only
    // its number, or has none.
    private static string BesideItsNumber(string pin)
    {
        string text = pin.Trim();

        return ComponentContent.PinNumberOf(text) is null
            ? string.Empty
            : text[text.TakeWhile(char.IsAsciiDigit).Count()..].Trim();
    }

    private static bool SameLabel(string rowLabel, string label) =>
        label.Trim().Length > 0 && ComponentContent.SameText(rowLabel, label);

    private static bool SameText(string a, string b) =>
        string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);

    private static string Joined(string separator, params string?[] parts) =>
        string.Join(separator, parts.Select(part => part?.Trim() ?? string.Empty).Where(part => part.Length > 0));
}
