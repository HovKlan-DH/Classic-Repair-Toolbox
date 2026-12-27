using System.Globalization;
using Avalonia;

namespace CRT.Mobile.KiCad;

// A label naming the net of the wire it sits on - a local, global or hierarchical label, or a
// power symbol's pin.
internal sealed record SheetLabel(string Text, string NormalizedText, Point? At);

// A child sheet drawn on its parent: the name the parent gives it, its file, and its pins - a
// pin's name is the child's label, its position where the parent's wire lands.
internal sealed record ChildSheet(string? SheetName, string? FileName, IReadOnlyList<SheetPin> Pins);

internal sealed record SheetPin(string NormalizedName, Point? At);

// ###########################################################################################
// ONE .kicad_sch, AS FAR AS ITS NETS GO - as the desktop CRT's KiCadRawProjectLoader.Parse-
// Schematic reads it: the wires and polylines, the labels, the power symbols as labels, and the
// child sheets with their pins.
//
// A power symbol is a library symbol flagged "(power)" with a power_in pin; it names its net by
// its Value and by its pin's name - a label for each, as they differ on some boards (250469's
// "9V_UNREG" has a pin "+9V_UNREG", which is what its PCB calls the net).
//
// World bounds is the wires, the polylines and the labels' anchors - power symbols NOT
// included - as the desktop's KiCadFootprintMarks.SheetWorldBounds: every calibration a board
// saved for a sheet maps this rectangle onto its picture.
// ###########################################################################################
internal sealed class KiCadSheet
{
    public string FileName { get; init; } = string.Empty;
    public string DisplayName { get; init; } = string.Empty;
    public IReadOnlyList<IReadOnlyList<Point>> Wires { get; init; } = [];
    public IReadOnlyList<IReadOnlyList<Point>> Polylines { get; init; } = [];
    public IReadOnlyList<SheetLabel> Labels { get; init; } = [];
    public IReadOnlyList<SheetLabel> PowerLabels { get; init; } = [];
    public IReadOnlyList<ChildSheet> Children { get; init; } = [];
    public Rect WorldBounds { get; init; }

    // Every label naming a net: the drawn ones, then the power symbols.
    public IEnumerable<SheetLabel> NetLabels => this.Labels.Concat(this.PowerLabels);

    // `displayName`: what the parent sheet calls it; a root sheet is named by its file.
    public static KiCadSheet Read(SNode root, string fileName, string? displayName)
    {
        List<IReadOnlyList<Point>> wires = KiCadSheet.PathsOf(root, "wire");
        List<IReadOnlyList<Point>> polylines = KiCadSheet.PathsOf(root, "polyline");

        var labels = new List<SheetLabel>();

        foreach (string kind in (string[])["label", "global_label", "hierarchical_label"])
        {
            foreach (SNode node in root.Children(kind))
            {
                string text = node.Arg(0) ?? string.Empty;
                labels.Add(new SheetLabel(text, NetNames.Normalize(text), SNodes.AtOf(node.Child("at"))?.At));
            }
        }

        var bounds = new WorldBox();

        foreach (Point point in wires.Concat(polylines).SelectMany(p => p))
            bounds.Include(point);

        foreach (SheetLabel label in labels)
            bounds.Include(label.At);

        return new KiCadSheet
        {
            FileName = fileName,
            DisplayName = string.IsNullOrWhiteSpace(displayName) ? Path.GetFileNameWithoutExtension(fileName) : displayName,
            Wires = wires,
            Polylines = polylines,
            Labels = labels,
            PowerLabels = KiCadSheet.PowerLabelsOf(root),
            Children = KiCadSheet.ChildrenOf(root),
            WorldBounds = bounds.Rect,
        };
    }

    private static List<IReadOnlyList<Point>> PathsOf(SNode root, string kind) =>
        root.Children(kind).Select(node => (IReadOnlyList<Point>)SNodes.PointsOf(node)).ToList();

    internal static List<ChildSheet> ChildrenOf(SNode root)
    {
        var result = new List<ChildSheet>();

        foreach (SNode sheet in root.Children("sheet"))
        {
            string? sheetName = null;
            string? fileName = null;

            foreach (SNode property in sheet.Children("property"))
            {
                if (string.Equals(property.Arg(0), "Sheetname", StringComparison.OrdinalIgnoreCase))
                    sheetName = property.Arg(1);
                else if (string.Equals(property.Arg(0), "Sheetfile", StringComparison.OrdinalIgnoreCase))
                    fileName = property.Arg(1);
            }

            var pins = sheet.Children("pin")
                .Where(pin => !string.IsNullOrWhiteSpace(pin.Arg(0)))
                .Select(pin => new SheetPin(NetNames.Normalize(pin.Arg(0)), SNodes.AtOf(pin.Child("at"))?.At))
                .ToList();

            result.Add(new ChildSheet(sheetName, fileName, pins));
        }

        return result;
    }

    // ---- Power symbols (the desktop's ExtractSchematicPowerLabels and ExtractLibraryDrawings) ----

    private sealed record Part(int Unit, int BodyStyle, bool Draws, List<SNode> Pins);

    private sealed class LibrarySymbol
    {
        public bool IsPower { get; set; }
        public List<Part> Parts { get; set; } = [];
    }

    private static List<SheetLabel> PowerLabelsOf(SNode root)
    {
        Dictionary<string, LibrarySymbol> library = KiCadSheet.LibraryOf(root);
        var result = new List<SheetLabel>();

        foreach (SNode symbol in root.Children("symbol"))
        {
            string libraryName = symbol.ChildValue("lib_name") ?? symbol.ChildValue("lib_id") ?? string.Empty;

            if (!library.TryGetValue(libraryName, out LibrarySymbol? drawing) || !drawing.IsPower ||
                SNodes.AtOf(symbol.Child("at")) is not { } at)
            {
                continue;
            }

            SNode? powerPin = KiCadSheet.PartsOf(drawing, symbol)
                .SelectMany(part => part.Pins)
                .FirstOrDefault(pin => string.Equals(pin.Arg(0), "power_in", StringComparison.OrdinalIgnoreCase));

            if (powerPin is null || SNodes.AtOf(powerPin.Child("at")) is not { } tip)
                continue;

            string? value = symbol.Children("property")
                .FirstOrDefault(property => string.Equals(property.Arg(0), "Value", StringComparison.OrdinalIgnoreCase))
                .Arg(1);

            Point onSheet = KiCadSheet.OnSheet(tip.At, at.At, at.Angle, symbol.ChildValue("mirror"));
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string? name in (string?[])[value, powerPin.Child("name").Arg(0)])
            {
                string text = name?.Trim() ?? string.Empty;

                if (text.Length > 0 && text != "~" && names.Add(NetNames.Normalize(text)))
                    result.Add(new SheetLabel(text, NetNames.Normalize(text), onSheet));
            }
        }

        return result;
    }

    // The library symbols the sheet keeps a copy of, by name; one "extends" another takes its
    // power flag, and its drawing when it has none of its own.
    private static Dictionary<string, LibrarySymbol> LibraryOf(SNode root)
    {
        var result = new Dictionary<string, LibrarySymbol>(StringComparer.Ordinal);

        if (root.Child("lib_symbols") is not { } library)
            return result;

        var parents = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (SNode symbol in library.Children("symbol"))
        {
            if (symbol.Arg(0) is not { } name || string.IsNullOrWhiteSpace(name))
                continue;

            var parts = new List<Part> { KiCadSheet.PartOf(symbol, 0, 0) };

            foreach (SNode unitNode in symbol.Children("symbol"))
            {
                (int unit, int bodyStyle) = KiCadSheet.UnitAndBodyStyleOf(unitNode.Arg(0));
                parts.Add(KiCadSheet.PartOf(unitNode, unit, bodyStyle));
            }

            result[name] = new LibrarySymbol { IsPower = symbol.Child("power") is not null, Parts = parts };

            if (symbol.ChildValue("extends") is { Length: > 0 } parent)
                parents[name] = parent;
        }

        foreach ((string name, string parent) in parents)
        {
            // The parent is named without its library: "74xx:74LS00" extends "74LS01".
            int colon = name.IndexOf(':');
            string sameLibrary = colon >= 0 ? name[..(colon + 1)] + parent : parent;

            if (result.TryGetValue(sameLibrary, out LibrarySymbol? drawing) || result.TryGetValue(parent, out drawing))
            {
                LibrarySymbol own = result[name];
                own.IsPower |= drawing.IsPower;

                if (own.Parts.All(part => !part.Draws && part.Pins.Count == 0))
                    own.Parts = drawing.Parts;
            }
        }

        return result;
    }

    // "74LS00_2_1" is unit 2 in body style 1; anything else is common to all.
    private static (int Unit, int BodyStyle) UnitAndBodyStyleOf(string? unitName)
    {
        string[] parts = (unitName ?? string.Empty).Split('_');

        return parts.Length >= 3 &&
               int.TryParse(parts[^2], NumberStyles.Integer, CultureInfo.InvariantCulture, out int unit) &&
               int.TryParse(parts[^1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int bodyStyle)
            ? (unit, bodyStyle)
            : (0, 0);
    }

    // A part's pins, and whether it draws anything - the desktop keeps the points its lines reach;
    // only whether there are any is asked of them here.
    private static Part PartOf(SNode node, int unit, int bodyStyle)
    {
        bool draws =
            node.Children("rectangle").Any(r => SNodes.PointOf(r.Child("start")) is not null || SNodes.PointOf(r.Child("end")) is not null) ||
            node.Children("polyline").Concat(node.Children("bezier")).Any(line => (line.Child("pts") ?? line).Children("xy").Any(xy => SNodes.PointOf(xy) is not null)) ||
            node.Children("circle").Any(circle => SNodes.PointOf(circle.Child("center")) is not null) ||
            node.Children("arc").Any(arc => SNodes.PointOf(arc.Child("start")) is not null || SNodes.PointOf(arc.Child("mid")) is not null || SNodes.PointOf(arc.Child("end")) is not null);

        return new Part(unit, bodyStyle, draws, node.Children("pin").ToList());
    }

    // The parts one placed symbol draws: its unit's and those common to all, in its body style.
    private static IEnumerable<Part> PartsOf(LibrarySymbol drawing, SNode symbol)
    {
        int unit = KiCadSheet.IntOf(symbol.ChildValue("unit"), 1);
        int bodyStyle = KiCadSheet.IntOf(symbol.ChildValue("body_style") ?? symbol.ChildValue("convert"), 1);

        return drawing.Parts.Where(part => (part.Unit == 0 || part.Unit == unit) && (part.BodyStyle == 0 || part.BodyStyle == bodyStyle));
    }

    private static int IntOf(string? text, int fallback) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : fallback;

    // Where a point of a library symbol (drawn Y up) lands on the sheet (Y down): turned by the
    // symbol's angle, then mirrored - the desktop's KiCadSymbolPlacement.OnSheet, whose order was
    // measured on every board it ships.
    internal static Point OnSheet(Point point, Point at, double angle, string? mirror)
    {
        int turn = (((int)Math.Round(angle) % 360) + 360) % 360;
        (double x, double y) = turn switch
        {
            90 => (-point.Y, -point.X),
            180 => (-point.X, point.Y),
            270 => (point.Y, point.X),
            _ => (point.X, -point.Y),
        };

        if (string.Equals(mirror, "x", StringComparison.OrdinalIgnoreCase))
            y = -y;
        else if (string.Equals(mirror, "y", StringComparison.OrdinalIgnoreCase))
            x = -x;

        return new Point(at.X + x, at.Y + y);
    }
}
