using System.Collections.Concurrent;
using Avalonia;
using CRT.Mobile.Data;

namespace CRT.Mobile.KiCad;

internal enum ViewKind
{
    PcbTop,
    PcbBottom,
    Sheet,
}

// What a picture can show of the KiCad data: a side of a PCB file, or a sheet. `Source` is the
// PCB's or the sheet's index; DisplayName is what a schematic's "cadName" names it by.
internal sealed record KiCadView(ViewKind Kind, string DisplayName, int Source)
{
    public bool IsPcb => this.Kind != ViewKind.Sheet;

    // The copper of the side a picture shows, and of the other side.
    public string Layer => this.Kind == ViewKind.PcbBottom ? "B.Cu" : "F.Cu";

    public string OtherLayer => this.Kind == ViewKind.PcbBottom ? "F.Cu" : "B.Cu";
}

// ###########################################################################################
// A BOARD'S KiCad DATA, LOADED AS THE DESKTOP CRT LOADS IT - its KiCadRawProjectLoader.LoadAsync,
// and the rules for which of the board's files it reads (BoardKiCadFolder, KiCadRawFileScanner):
//
//   - the files listed under "KiCad data/" of the three types it reads, minus those in a folder
//     KiCad or a tool leaves (".git", "*-backups", "fp-info-cache") and hidden ones, in order of
//     their names; a .kicad_pro brings in the .kicad_pcb and .kicad_sch named like it;
//   - each PCB is two views, "<file> - PCB Top" and "<file> - PCB Bottom";
//   - the sheets are loaded from their roots - sheets no other sheet names as a child - each
//     child through its parent, which gives it its name (its "Sheetname"); a child is followed
//     only to another of the board's own files;
//   - the board's component labels are matched against the FIRST PCB only.
//
// Which view a picture shows (ViewFor) is the desktop Schematics tab's ResolveKiCadViewForSchematic-
// Name. Nothing here touches Avalonia's drawing; PictureTraces draws.
// ###########################################################################################
internal sealed class KiCadProject
{
    private const string TopReplica = "Top (replica)";
    private const string BottomReplica = "Bottom (replica)";

    private static readonly string[] ReadExtensions = [".kicad_pcb", ".kicad_pro", ".kicad_sch"];

    private readonly ConcurrentDictionary<(int, string, string), NetGraph> graphs = new();

    public IReadOnlyList<KiCadPcb> Pcbs { get; private init; } = [];

    public IReadOnlyList<KiCadSheet> Sheets { get; private init; } = [];

    public IReadOnlyList<KiCadView> Views { get; private init; } = [];

    // For each sheet, by index: its nets' wires (SheetNets).
    public IReadOnlyList<Dictionary<string, List<IReadOnlyList<Point>>>> SheetNetIndex { get; private init; } = [];

    // The names of the board's files the KiCad data is read from, in the order it is read.
    public static List<string> FilesOf(BoardFile board)
    {
        List<string> listed = board.Files
            .Select(file => file.Name)
            .Where(KiCadProject.IsRead)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Order(StringComparer.OrdinalIgnoreCase)
            .ToList();

        var known = new HashSet<string>(listed, StringComparer.OrdinalIgnoreCase);
        var result = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string name in listed)
        {
            if (seen.Add(name))
                result.Add(name);

            if (!name.EndsWith(".kicad_pro", StringComparison.OrdinalIgnoreCase))
                continue;

            string stem = name[..^".kicad_pro".Length];

            foreach (string sibling in (string[])[stem + ".kicad_pcb", stem + ".kicad_sch"])
            {
                if (known.Contains(sibling) && seen.Add(sibling))
                    result.Add(listed.First(n => string.Equals(n, sibling, StringComparison.OrdinalIgnoreCase)));
            }
        }

        // The project file itself holds nothing read.
        return result.Where(name => !name.EndsWith(".kicad_pro", StringComparison.OrdinalIgnoreCase)).ToList();
    }

    // "KiCad data/Pages/x.kicad_sch": inside the folder, of a type read, in no folder passed over.
    private static bool IsRead(string name)
    {
        string[] parts = name.Replace('\\', '/').Trim().TrimStart('/').Split('/');

        if (parts.Length < 2 || !string.Equals(parts[0], "KiCad data", StringComparison.OrdinalIgnoreCase))
            return false;

        string file = parts[^1];

        if (file.StartsWith('.') || !KiCadProject.ReadExtensions.Any(e => file.EndsWith(e, StringComparison.OrdinalIgnoreCase)))
            return false;

        return !parts[1..^1].Any(folder =>
            folder.StartsWith('.') ||
            folder.EndsWith("-backups", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(folder, "fp-info-cache", StringComparison.OrdinalIgnoreCase));
    }

    // `files`: each of FilesOf's names with where it is on the phone, in that order.
    public static KiCadProject Load(IReadOnlyList<(string Name, string Path)> files, CancellationToken cancel = default)
    {
        var pcbs = new List<KiCadPcb>();
        var sheetRoots = new Dictionary<string, SNode>(StringComparer.OrdinalIgnoreCase);
        var sheetNames = new List<string>();

        foreach ((string name, string path) in files)
        {
            cancel.ThrowIfCancellationRequested();

            if (name.EndsWith(".kicad_pcb", StringComparison.OrdinalIgnoreCase))
            {
                if (KiCadProject.TryRead(path, "kicad_pcb", cancel) is { } root)
                    pcbs.Add(KiCadPcb.Read(root, Path.GetFileName(name)));
            }
            else if (name.EndsWith(".kicad_sch", StringComparison.OrdinalIgnoreCase) && !sheetRoots.ContainsKey(name))
            {
                if (KiCadProject.TryRead(path, "kicad_sch", cancel) is { } root)
                {
                    sheetRoots[name] = root;
                    sheetNames.Add(name);
                }
            }
        }

        List<KiCadSheet> sheets = KiCadProject.LoadSheets(sheetNames, sheetRoots);

        var views = new List<KiCadView>();

        for (int i = 0; i < pcbs.Count; i++)
        {
            string stem = Path.GetFileNameWithoutExtension(pcbs[i].FileName);
            views.Add(new KiCadView(ViewKind.PcbTop, $"{stem} - PCB Top", i));
            views.Add(new KiCadView(ViewKind.PcbBottom, $"{stem} - PCB Bottom", i));
        }

        for (int i = 0; i < sheets.Count; i++)
            views.Add(new KiCadView(ViewKind.Sheet, sheets[i].DisplayName, i));

        return new KiCadProject
        {
            Pcbs = pcbs,
            Sheets = sheets,
            Views = views,
            SheetNetIndex = SheetNets.Index(sheets),
        };
    }

    // A file that cannot be read is left out, as the desktop logs it and goes on; a file nested
    // past what is allowed is such a file too.
    private static SNode? TryRead(string path, string head, CancellationToken cancel)
    {
        try
        {
            return SExpression.ReadRoot(path, head, cancel);
        }
        catch (Exception e) when (e is IOException or InvalidDataException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    // Root sheets first, each child reached through its parent; then whatever was not reached.
    private static List<KiCadSheet> LoadSheets(List<string> names, Dictionary<string, SNode> roots)
    {
        var sheets = new List<KiCadSheet>();
        var children = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach ((string name, SNode root) in roots)
        {
            foreach (ChildSheet child in KiCadSheet.ChildrenOf(root))
            {
                if (KiCadProject.ChildOf(name, child.FileName, roots) is { } childName)
                    children.Add(childName);
            }
        }

        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Load(string name, string? displayName)
        {
            if (!visited.Add(name) || !roots.TryGetValue(name, out SNode? root))
                return;

            KiCadSheet sheet = KiCadSheet.Read(root, Path.GetFileName(name), displayName);
            sheets.Add(sheet);

            foreach (ChildSheet child in sheet.Children)
            {
                if (KiCadProject.ChildOf(name, child.FileName, roots) is { } childName)
                    Load(childName, child.SheetName);
            }
        }

        foreach (string name in names.Where(n => !children.Contains(n)))
            Load(name, null);

        foreach (string name in names)
            Load(name, null);

        return sheets;
    }

    // The board file a parent's "Sheetfile" names - relative to the parent's folder - when it is
    // one of the board's own sheets; null for any other.
    internal static string? ChildOf(string parentName, string? sheetFile, IReadOnlyDictionary<string, SNode> roots)
    {
        if (string.IsNullOrWhiteSpace(sheetFile))
            return null;

        var parts = parentName.Replace('\\', '/').Split('/').SkipLast(1).ToList();

        foreach (string part in sheetFile.Replace('\\', '/').Split('/'))
        {
            if (part is "" or ".")
                continue;

            if (part == "..")
            {
                if (parts.Count == 0)
                    return null;

                parts.RemoveAt(parts.Count - 1);
                continue;
            }

            parts.Add(part);
        }

        string path = string.Join('/', parts);

        return roots.Keys.FirstOrDefault(name => string.Equals(name, path, StringComparison.OrdinalIgnoreCase));
    }

    // The view a schematic shows: the one its "cadName" names - or its own name, when it gives
    // none - then "Top (replica)" and "Bottom (replica)" as the first PCB's sides, then a name like
    // "Schematics #2 of 3" as the second sheet.
    public KiCadView? ViewFor(string schematicName, string? cadName)
    {
        if (this.Views.Count == 0 || string.IsNullOrWhiteSpace(schematicName))
            return null;

        string target = string.IsNullOrWhiteSpace(cadName) ? schematicName : cadName.Trim();

        if (this.Views.FirstOrDefault(v => string.Equals(v.DisplayName, target, StringComparison.OrdinalIgnoreCase)) is { } exact)
            return exact;

        if (string.Equals(target, KiCadProject.TopReplica, StringComparison.OrdinalIgnoreCase))
            return this.Views.FirstOrDefault(v => v.Kind == ViewKind.PcbTop);

        if (string.Equals(target, KiCadProject.BottomReplica, StringComparison.OrdinalIgnoreCase))
            return this.Views.FirstOrDefault(v => v.Kind == ViewKind.PcbBottom);

        if (KiCadProject.PageOrdinalOf(target) is { } page)
        {
            List<KiCadView> sheets = this.Views.Where(v => v.Kind == ViewKind.Sheet).OrderBy(v => v.Source).ToList();

            if (page - 1 < sheets.Count)
                return sheets[page - 1];
        }

        return null;
    }

    // Whether a picture may show one of the views ViewFor finds - judged from the board's lists,
    // before any KiCad file is fetched, so a picture of none ("Board layout") costs no download of
    // a PCB file that can be 45 MB. `files`: FilesOf's names. A picture naming a view in its
    // "cadName", or calibrated against one, may; else its own name must be a view the files' names
    // make: a PCB's side, a sheet named by its file, "Top (replica)", "Bottom (replica)" or "#n of
    // m". A child sheet's own name is its parent's to give, read only from the parent: a picture
    // showing a child by that name names it in its "cadName" or has a calibration row, as every
    // shipped one does (ShippedKiCadTests).
    public static bool MayShowView(BoardFile board, SchematicRow schematic, IReadOnlyList<string> files)
    {
        if (files.Count == 0 || string.IsNullOrWhiteSpace(schematic.Name))
            return false;

        string name = schematic.Name.Trim();

        if (!string.IsNullOrWhiteSpace(schematic.CadName) ||
            board.KiCadCalibrations.Any(c => string.Equals(c.Schematic.Trim(), name, StringComparison.OrdinalIgnoreCase)))
        {
            return true;
        }

        bool IsPcb(string file) => file.EndsWith(".kicad_pcb", StringComparison.OrdinalIgnoreCase);
        bool Is(string other) => string.Equals(name, other, StringComparison.OrdinalIgnoreCase);

        if (files.Any(IsPcb) && (Is(KiCadProject.TopReplica) || Is(KiCadProject.BottomReplica)))
            return true;

        if (files.Any(file => !IsPcb(file)) && KiCadProject.PageOrdinalOf(name) is not null)
            return true;

        return files.Any(file =>
        {
            string stem = Path.GetFileNameWithoutExtension(file);
            return IsPcb(file) ? Is($"{stem} - PCB Top") || Is($"{stem} - PCB Bottom") : Is(stem);
        });
    }

    // "Schematics #1 of 2" -> 1 (the desktop's KiCadLayerGeometry.TryExtractSchematicPageOrdinal).
    internal static int? PageOrdinalOf(string name)
    {
        int hash = name.IndexOf('#');
        int of = name.IndexOf(" of ", StringComparison.OrdinalIgnoreCase);

        if (hash < 0 || of <= hash)
            return null;

        string digits = new(name[(hash + 1)..of].Where(char.IsDigit).ToArray());

        return int.TryParse(digits, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int page) && page > 0
            ? page
            : null;
    }

    // The nets of the components labelled so - by their pads on the first PCB.
    public HashSet<string> NetsOf(IReadOnlySet<string> references)
    {
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        if (this.Pcbs.Count == 0 || references.Count == 0)
            return result;

        foreach (KiCadFootprint footprint in this.Pcbs[0].Footprints.Where(f => references.Contains(f.Reference.Trim())))
        {
            foreach (KiCadPad pad in footprint.Pads)
            {
                if (pad.Net?.NormalizedName.Trim() is { Length: > 0 } name)
                    result.Add(name);
            }
        }

        return result;
    }

    // One net's copper on one side of one PCB, made once.
    public NetGraph GraphOf(int pcb, string netId, string layer) =>
        this.graphs.GetOrAdd((pcb, netId, layer), _ => new NetGraph(this.Pcbs[pcb], this.Pcbs[pcb].ByNetId[netId], layer));
}
