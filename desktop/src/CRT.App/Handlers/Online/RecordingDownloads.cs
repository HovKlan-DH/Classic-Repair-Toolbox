using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.OnlineHandling
{
    // ###########################################################################################
    // THE OSCILLOSCOPE RECORDINGS A DATA CHECK DOWNLOADS (the deep capture plan, phase 2, 2026-12-02; owner decision, 2026-12-01: on
    // unless somebody opts out - the "Configuration" tab's "Download oscilloscope recordings").
    //
    // *** A RECORDING IS NOT IN THE DATA MANIFEST *** - every CRT downloads all a manifest lists, and one before 4.1 could show none
    // (DataChecksumManifest.Scan). It is found by the board file naming it instead: a stored file's place is its checksum, and its
    // address is where the manifest says its own files are. The entries made here go through the very same validation and
    // download as a manifest's (OnlineServices.SyncFilesAsync): the server the manifest came from, inside the data folder, the
    // bytes of that checksum or none.
    // ###########################################################################################
    internal static class RecordingDownloads
    {
        // ###########################################################################################
        // An entry per recording `named` - by the board files of the boards to download for - each once. None when the manifest
        // does not say where its files are.
        // ###########################################################################################
        public static List<DataFileEntry> Of(IReadOnlyList<DataFileEntry> manifest, IEnumerable<BoardDocument.StoredFileRow> named)
        {
            ArgumentNullException.ThrowIfNull(manifest);
            ArgumentNullException.ThrowIfNull(named);

            if (RecordingDownloads.BaseAddressOf(manifest) is not { } baseAddress)
                return [];

            return named
                .Where(file => OscilloscopeRecording.IsRecording(file.Name) && DataTreeLayout.IsSha256(file.Sha256))
                .Select(file => (Path: DataTreeLayout.StoredFilePath(file.Sha256, file.Name), Sha256: file.Sha256.Trim().ToLowerInvariant()))
                .DistinctBy(file => file.Path, StringComparer.OrdinalIgnoreCase)
                .OrderBy(file => file.Path, StringComparer.Ordinal)
                .Select(file => new DataFileEntry { File = file.Path, Checksum = file.Sha256, Url = baseAddress + RecordingDownloads.Escaped(file.Path) })
                .ToList();
        }

        // ###########################################################################################
        // Of the files a draft lists, those whose bytes are not in its own store: what it holds itself is asked of nobody. A
        // draft's own recordings - captured here, published nowhere - were asked of the server at every check, and each one's 404
        // listed as a problem (2026-12-02).
        // ###########################################################################################
        public static IEnumerable<BoardDocument.StoredFileRow> NotHeldIn(string draftFolder, IEnumerable<BoardDocument.StoredFileRow> listed)
        {
            ArgumentNullException.ThrowIfNull(listed);

            return listed.Where(file =>
                !DataTreeLayout.IsSha256(file.Sha256) ||
                !File.Exists(Path.Combine(draftFolder, DataTreeLayout.StoredFilePath(file.Sha256, file.Name).Replace('/', Path.DirectorySeparatorChar))));
        }

        // "https://.../app-data-v4/Data/" - an entry's address without its own path, which every entry's begins with.
        private static string? BaseAddressOf(IReadOnlyList<DataFileEntry> manifest)
        {
            foreach (DataFileEntry entry in manifest)
            {
                string escaped = RecordingDownloads.Escaped(entry.File);

                if (escaped.Length > 0 && entry.Url.EndsWith("/" + escaped, StringComparison.Ordinal))
                    return entry.Url[..^escaped.Length];
            }

            return null;
        }

        // As the server writes a manifest's addresses: each segment escaped on its own (DataChecksumManifest.Scan).
        private static string Escaped(string path) =>
            string.Join("/", (path ?? string.Empty).Replace('\\', '/').Split('/').Select(Uri.EscapeDataString));
    }
}
