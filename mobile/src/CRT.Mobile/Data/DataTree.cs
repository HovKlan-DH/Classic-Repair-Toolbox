namespace CRT.Mobile.Data;

// ###########################################################################################
// WHERE THINGS ARE IN THE DATA THE DESKTOP CRT PUBLISHES - the same rules as its
// CRT.Data/DataTreeLayout.cs, which writes the tree:
//
//   https://classic-repair-toolbox.dk/app-data-v4/Data/
//     Classic-Repair-Toolbox.v4.0.0.json      the main file: every board, in list order
//     <board id>/board.json                    one board, everything about it
//     Files/<ab>/<sha256>.<ext>                every file's bytes, stored once under their checksum
//
// The tree is the desktop CRT's public data API: it only ever ADDS to it, so these addresses
// stay valid for every installed copy of this app. If DataTreeLayout's rules change, these
// change with them.
// ###########################################################################################
internal static class DataTree
{
    public static readonly Uri LiveRoot = new("https://classic-repair-toolbox.dk/app-data-v4/Data/");

    // The format this app reads. A main or board file of a HIGHER version was written by a
    // later CRT that changed something this app cannot read, and is refused - as the desktop
    // CRT refuses one (DataTooNewException).
    public const int FormatVersion = 1;

    public const string MainFilePath = "Classic-Repair-Toolbox.v4.0.0.json";

    // "Commodore/C64/250407/board.json"
    public static string BoardFilePath(string boardId) => $"{boardId.Trim().Trim('/')}/board.json";

    // "Files/82/829d...ca07.png" - where the bytes of a file with this checksum are stored.
    public static string StoredFilePath(string sha256, string name)
    {
        if (!DataTree.IsSha256(sha256))
            throw new InvalidDataException($"[{sha256}] is not a lower-case SHA-256.");

        return $"Files/{sha256[..2]}/{sha256}{DataTree.StoredExtension(name)}";
    }

    public static bool IsSha256(string? value) =>
        value is { Length: 64 } && value.All(c => c is (>= '0' and <= '9') or (>= 'a' and <= 'f'));

    // ".pdf" for "Datasheets/7406.PDF": the board's name's extension, lower-cased, and left off
    // when it is not plain letters, digits and "_" - DataTreeLayout.StoredExtension's rule, which
    // the server's file names were made by.
    public static string StoredExtension(string? name)
    {
        string extension = Path.GetExtension(name ?? string.Empty).ToLowerInvariant();

        bool usable = extension.Length is >= 2 and <= 17 &&
                      extension.Skip(1).All(c => c is (>= 'a' and <= 'z') or (>= '0' and <= '9') or '_');

        return usable ? extension : string.Empty;
    }

    // The address of a path in the tree, each part escaped: "ZX Spectrum/..." is "ZX%20Spectrum/...".
    public static Uri AddressOf(Uri root, string treePath) =>
        new(root, string.Join('/', treePath.Split('/').Select(Uri.EscapeDataString)));
}
