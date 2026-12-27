using System.Text.Json;
using System.Text.Json.Serialization.Metadata;

namespace CRT.Mobile.Data;

// ###########################################################################################
// ONLY WHAT IS STILL USED IS KEPT ON THE PHONE (owner request, 2026-12-13: "always do this
// clean-up, so only files mapped are being kept") - the desktop CRT's "Delete orphan and non-used
// files" (DataManager.DeleteOrphanAndUnusedFilesAsync, its map CollectAllReferencedDataFiles),
// here always on. When the desktop's rule changes, this changes with it.
//
// MAPPED - kept - are the main file, the saved file of each board the main file lists, and every
// stored file those board files name (Files/<ab>/<sha256>.<ext>), each with its ETag beside it.
// Everything else in the cache goes: a board the main file no longer lists; a picture, baseline or
// datasheet only an older version of its board's file named - a stored file is named by its
// checksum, so a changed one is a new file, and the old one was kept for good; a download's part
// left behind. The desktop maps the server's manifest too, as it keeps every file; the phone keeps
// only what was opened, so its own saved files are the whole map.
//
// *** FAIL CLOSED, AS THE DESKTOP'S. *** A main file that is missing or will not read, or a listed
// board's saved file that will not read, names an UNKNOWN set of files - not none - so nothing at
// all is deleted.
//
// *** NOTHING WRITTEN JUST BEFORE OR DURING THE RUN. *** A board file saved, or a file downloaded,
// while the map is made is newer than the map, and a download still writing its part keeps it new:
// both are kept, and judged at the next run. So are folders made since (a download about to write
// into one), and the 256 folders Files/00 - Files/ff, even when empty.
// ###########################################################################################
public static class CacheCleanup
{
    // What a run deleted: files, and their bytes.
    public sealed record Result(int Files, long Bytes);

    // How long before the run a file or folder counts as just written, and is kept.
    internal static readonly TimeSpan JustWritten = TimeSpan.FromMinutes(5);

    private static readonly Result Nothing = new(0, 0);

    public static Result Run(string cacheFolder) => CacheCleanup.Run(cacheFolder, DateTime.UtcNow - CacheCleanup.JustWritten);

    // `keepFromUtc`: a file or folder written from then on is kept.
    internal static Result Run(string cacheFolder, DateTime keepFromUtc)
    {
        if (!Directory.Exists(cacheFolder))
            return CacheCleanup.Nothing;

        string root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(cacheFolder)) + Path.DirectorySeparatorChar;

        if (CacheCleanup.Map(root) is not { } mapped)
            return CacheCleanup.Nothing;

        int files = 0;
        long bytes = 0;

        try
        {
            foreach (string path in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
            {
                string full = Path.GetFullPath(path);

                // Strictly inside the cache, as the desktop checks inside its data folder.
                if (!full.StartsWith(root, StringComparison.Ordinal) ||
                    mapped.Contains(CacheCleanup.Relative(root, full)))
                {
                    continue;
                }

                try
                {
                    var file = new FileInfo(full);

                    if (file.LastWriteTimeUtc >= keepFromUtc)
                        continue;

                    long length = file.Length;
                    file.Delete();
                    files++;
                    bytes += length;
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    // Left for the next run.
                }
            }

            CacheCleanup.DeleteEmptyFolders(root, keepFromUtc);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // A folder that would not be walked: what was deleted so far stays deleted, the rest
            // waits for the next run.
        }

        return new Result(files, bytes);
    }

    // ###########################################################################################
    // Every file a saved list maps, by its path in the cache ("main.json", "boards/<x>/board.json",
    // "Files/ab/<sha256>.png") - or null when one of those lists cannot be read, and the map would
    // be incomplete.
    // ###########################################################################################
    private static HashSet<string>? Map(string root)
    {
        var mapped = new HashSet<string>(StringComparer.Ordinal);

        if (CacheCleanup.Read(Path.Combine(root, DataClient.MainCopyName), DataJson.Default.MainFile, main => main.FormatVersion) is not { } main)
            return null;

        mapped.Add(DataClient.MainCopyName);
        mapped.Add(DataClient.MainCopyName + DataClient.EtagSuffix);

        foreach (BoardListing listing in main.Boards.Where(listing => !string.IsNullOrWhiteSpace(listing.BoardId)))
        {
            string copy = DataClient.BoardCopyName(listing.BoardId);

            // Never opened on this phone: nothing of it is here.
            if (!File.Exists(Path.Combine(root, copy)))
                continue;

            if (CacheCleanup.Read(Path.Combine(root, copy), DataJson.Default.BoardFile, board => board.FormatVersion) is not { } board)
                return null;

            mapped.Add(copy);
            mapped.Add(copy + DataClient.EtagSuffix);

            foreach (StoredFileRow file in board.Files.Where(file => DataTree.IsSha256(file.Sha256)))
                mapped.Add(DataTree.StoredFilePath(file.Sha256, file.Name));
        }

        return mapped;
    }

    // A saved list, or null when it is missing, will not read, or is not this app's format.
    private static T? Read<T>(string path, JsonTypeInfo<T> type, Func<T, int> versionOf)
        where T : class
    {
        try
        {
            T? value = JsonSerializer.Deserialize(File.ReadAllBytes(path), type);
            return value is not null && versionOf(value) is >= 1 and <= DataTree.FormatVersion ? value : null;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException)
        {
            return null;
        }
    }

    // The deepest first, so a board's folder emptied of its files goes too. Never the cache itself,
    // its top folders, or Files/<ab>.
    private static void DeleteEmptyFolders(string root, DateTime keepFromUtc)
    {
        foreach (string folder in Directory.EnumerateDirectories(root, "*", SearchOption.AllDirectories).OrderByDescending(path => path.Length))
        {
            int depth = CacheCleanup.Relative(root, Path.GetFullPath(folder)).Count(c => c == '/');
            bool isStoreShard = depth == 1 && CacheCleanup.Relative(root, Path.GetFullPath(folder)).StartsWith("Files/", StringComparison.Ordinal);

            if (depth == 0 || isStoreShard)
                continue;

            try
            {
                if (Directory.GetCreationTimeUtc(folder) < keepFromUtc && !Directory.EnumerateFileSystemEntries(folder).Any())
                    Directory.Delete(folder);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                // Left for the next run.
            }
        }
    }

    private static string Relative(string root, string fullPath) =>
        Path.GetRelativePath(root, fullPath).Replace('\\', '/');
}
