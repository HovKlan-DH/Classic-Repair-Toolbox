using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // WHETHER A FILE A ROW NAMES IS THERE - asked by BoardDataChecks, answered differently by
    // whoever runs the checks:
    //
    //   - the SERVER (SuppliedFileLookup): the paths the submission carries, compared exactly as
    //     the server's filesystem will, with a case-insensitive second look only to say "spelled
    //     differently" rather than "missing" - SubmissionValidator's rule since Phase 3;
    //   - the DRAFTS TAB and the launch log (DiskFileLookup): the files on this computer, found the
    //     way a submit finds them (SubmissionFileLocator - the draft's own copy first, then the
    //     downloaded data).
    //
    // `Where` is the phrase the message uses for that place, so the server's words stay exactly as
    // they were ("which is not in the submission") and the table's read naturally ("which is not
    // on this computer").
    // ###########################################################################################
    public interface IBoardFileLookup
    {
        string Where { get; }

        BoardFileLookupResult Check(string path);
    }

    public enum BoardFileState
    {
        Found,

        // Not there at all.
        Missing,

        // There, but spelled with different capitalisation - Actual says how.
        CaseDiffers,

        // There, and holding no bytes (SubmissionFileRules.EmptyFileMessage). Only this computer's view
        // can say so: the server's view knows names, and judges sizes in SubmissionFileRules.
        Empty
    }

    public readonly record struct BoardFileLookupResult(BoardFileState State, string Actual = "")
    {
        public static BoardFileLookupResult Found { get; } = new(BoardFileState.Found);

        public static BoardFileLookupResult Missing { get; } = new(BoardFileState.Missing);

        public static BoardFileLookupResult Empty { get; } = new(BoardFileState.Empty);
    }

    // ###########################################################################################
    // The server's view: the set of paths a submission supplies. Ordinal first, as the server's
    // filesystem compares; the case-insensitive copy is ONLY for the better message - see
    // SubmissionValidator's header on why making the comparison itself case-insensitive would
    // accept genuinely broken data.
    // ###########################################################################################
    public sealed class SuppliedFileLookup : IBoardFileLookup
    {
        private readonly HashSet<string> thisExact;
        private readonly Dictionary<string, string> thisIgnoringCase = new(StringComparer.OrdinalIgnoreCase);

        public SuppliedFileLookup(IEnumerable<string> suppliedPaths)
        {
            ArgumentNullException.ThrowIfNull(suppliedPaths);

            List<string> paths = suppliedPaths.ToList();
            this.thisExact = new HashSet<string>(paths, StringComparer.Ordinal);

            foreach (string path in paths)
                this.thisIgnoringCase.TryAdd(path, path);
        }

        public string Where => "in the submission";

        public BoardFileLookupResult Check(string path)
        {
            if (this.thisExact.Contains(path))
                return BoardFileLookupResult.Found;

            return this.thisIgnoringCase.TryGetValue(path, out string? actual)
                ? new BoardFileLookupResult(BoardFileState.CaseDiffers, actual)
                : BoardFileLookupResult.Missing;
        }
    }

    // ###########################################################################################
    // This computer's view: a draft's own folder, then the downloaded data - SubmissionFileLocator,
    // the very rule a submit uses to find the bytes it uploads, so "found" here means the submit
    // finds it too.
    //
    // *** A FILE IN THE DOWNLOADED DATA MUST BE SPELLED EXACTLY. *** Windows and macOS find
    // "u8.png" when the file is "U8.png"; the server, on Linux, does not - and it refuses a path
    // differing only by capitalisation from a published one (SubmissionFileRules'
    // path.case_collision_published). So a match there is checked segment by segment against the
    // real names, which also finds it on a case-sensitive disk where File.Exists alone says
    // "missing". A file in the DRAFT folder is uploaded under the name the row gives it, so its
    // spelling on disk does not matter.
    //
    // A FOUND answer is kept for the life of the lookup - one table, one launch check - since the
    // table asks again after every edit. Folder listings are kept too: a board's files sit in a
    // handful of folders.
    //
    // *** A FILE THAT WAS NOT THERE IS LOOKED FOR AGAIN (code review, 2026-10-04). *** Every answer
    // was kept, so a "file missing" error stayed on the open table's cell after the picture was put
    // in the draft folder - while the draft's row (DraftStatusReader.CountProblemsCached, which
    // already asks such paths again) and Submit no longer found anything wrong. A path not found as
    // cited is resolved afresh on every ask, and a folder listing it reads is read again when the
    // folder has been written since. Usually there are none, so it costs nothing. A file that
    // VANISHES is still only seen by a new lookup - the cached count's rule too: re-asking every
    // found file (thousands on a large board) after every edit is the cost this cache avoids.
    //
    // *** A LOOKUP KEPT FROM ONE CHECK TO THE NEXT ASKS ITS BOARD FILE FIRST (2026-11-16, performance
    // walkthrough). *** The draft's row is checked again after every save (DraftStatusReader), and a
    // new lookup each time asked every cited file six or seven times of the disk - some 3,000 files on
    // a large board, on the UI thread. A kept lookup remembers which stored bytes each name was found
    // as, and ForgetWhatTheListMoved lets go of only the names its board file now lists with other
    // bytes, or no more: one read of the board file instead of thousands of stat calls.
    // ###########################################################################################
    public sealed class DiskFileLookup : IBoardFileLookup
    {
        private readonly string thisDataRoot;
        private readonly string thisDraftBoardFolder;
        private readonly string? thisBoardIdentity;

        // Each name found, and the checksum of the stored bytes it was found as - "" when found
        // otherwise (a new file lying in the draft folder, an Excel-era path).
        private readonly Dictionary<string, string> thisFound = new(StringComparer.Ordinal);

        // The board file's list ForgetWhatTheListMoved last compared the found names with.
        private IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? thisListCompared;
        private readonly HashSet<string> thisAskedAndMissed = new(StringComparer.Ordinal);
        private readonly Dictionary<string, (DateTime Written, DateTime ReadAt, string[] Names)> thisListings = new(StringComparer.Ordinal);

        // The board files this lookup read, each read once while its stamp stays (code review,
        // 2026-10-25 - right after a save every file looked up parsed the whole board file again).
        private readonly BoardFileListings thisBoardFiles = new();

        internal BoardFileListings BoardFilesForTests => this.thisBoardFiles;

        // ###########################################################################################
        // *** A WRITE TIME ONLY PROVES SOMETHING ONCE IT IS OLDER THAN ITS OWN RESOLUTION (2026-10-05).
        // *** A folder written again within the same clock tick - about 16 ms on Windows, two seconds
        // on FAT - keeps the same write time, so a listing read in that tick looked current while a
        // rename had changed the folder under it ("case differs" stayed on a file put right; it failed
        // the suite one run in many). A listing read less than this after its folder was written is
        // therefore read again on the next ask. A folder left alone for a moment is trusted as before,
        // so the board's quiet folders still cost one stat call each.
        // ###########################################################################################
        internal static readonly TimeSpan WriteTimeResolution = TimeSpan.FromSeconds(2);

        // `draftBoardFolder` is empty for the downloaded data alone (the launch log). `boardIdentity`
        // is the board CRT identifies the files for (2026-10-25) - a CRT 4.0 board names its files,
        // and a board without a draft is found in its published board file (DraftFileResolver).
        public DiskFileLookup(string dataRoot, string draftBoardFolder, string? boardIdentity = null)
        {
            this.thisDataRoot = dataRoot ?? string.Empty;
            this.thisDraftBoardFolder = draftBoardFolder ?? string.Empty;
            this.thisBoardIdentity = boardIdentity;
        }

        public string Where => "on this computer";

        public BoardFileLookupResult Check(string path)
        {
            if (this.thisFound.ContainsKey(path))
                return BoardFileLookupResult.Found;

            // A recording need not be on this computer (the "Configuration" tab's "Download oscilloscope recordings"): one its
            // board file lists is the board's, by its checksum, and is submitted so (SubmissionClient.HashFilesAsync).
            if (OscilloscopeRecording.IsRecording(path) && this.IsListed(path))
                return BoardFileLookupResult.Found;

            // Asked before and not found: the folders it looks in may have been written since.
            BoardFileLookupResult answer = this.Resolve(path, again: this.thisAskedAndMissed.Contains(path), out string foundAt);

            if (answer.State == BoardFileState.Found)
            {
                this.thisFound[path] = DiskFileLookup.StoredChecksumOf(foundAt);
                this.thisAskedAndMissed.Remove(path);
            }
            else
            {
                this.thisAskedAndMissed.Add(path);
            }

            return answer;
        }

        // ###########################################################################################
        // Before a lookup kept from an earlier check is asked again: every name found is let go of
        // whose board file - the draft's, else the published board's - now lists it with other bytes,
        // or not at all, and every name found otherwise than as stored bytes, so each is looked for
        // afresh. Nothing is let go of while the board file's list is the one compared last time: a
        // file that VANISHES from where it was found is still only seen by a new lookup, as above.
        // ###########################################################################################
        public void ForgetWhatTheListMoved()
        {
            string boardFile = this.BoardFileListing();
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? listed =
                boardFile.Length == 0 ? null : this.thisBoardFiles.ListedIn(boardFile);

            if (ReferenceEquals(listed, this.thisListCompared))
                return;

            this.thisListCompared = listed;

            foreach ((string name, string checksum) in this.thisFound.ToList())
            {
                bool listedAsFound = checksum.Length > 0 &&
                    listed is not null &&
                    listed.TryGetValue(BoardFileNames.Normalise(name), out BoardDocument.StoredFileRow? row) &&
                    string.Equals(row.Sha256, checksum, StringComparison.OrdinalIgnoreCase);

                if (!listedAsFound)
                    this.thisFound.Remove(name);
            }
        }

        private bool IsListed(string path)
        {
            string boardFile = this.BoardFileListing();

            return boardFile.Length > 0 && this.thisBoardFiles.ListedIn(boardFile)?.ContainsKey(BoardFileNames.Normalise(path)) == true;
        }

        // The board file whose list names this lookup's files: the draft's when it has one, else the
        // published board's - "" for neither (an Excel-era draft, the downloaded data alone).
        private string BoardFileListing()
        {
            if (this.thisDraftBoardFolder.Length > 0)
            {
                string draft = Path.Combine(this.thisDraftBoardFolder, DataTreeLayout.BoardFileName);

                if (File.Exists(draft))
                    return draft;
            }

            return string.IsNullOrWhiteSpace(this.thisBoardIdentity)
                ? string.Empty
                : DraftBoardSource.PublishedPathOf(this.thisDataRoot, this.thisBoardIdentity);
        }

        // The checksum a stored file is named by ("Files/ab/<sha256>.png"), "" for any other file.
        private static string StoredChecksumOf(string path)
        {
            string name = Path.GetFileNameWithoutExtension(path);

            return DataTreeLayout.IsSha256(name) ? name.ToLowerInvariant() : string.Empty;
        }

        private BoardFileLookupResult Resolve(string path, bool again, out string foundAt)
        {
            bool located = SubmissionFileLocator.TryLocate(
                this.thisDataRoot, this.thisDraftBoardFolder, path, out string absolute, out _, this.thisBoardIdentity, this.thisBoardFiles);

            foundAt = located ? absolute : string.Empty;

            if (located && !this.IsUnderDataRoot(absolute))
                return DiskFileLookup.AnswerFor(absolute);

            if (this.thisDataRoot.Length == 0)
                return located ? DiskFileLookup.AnswerFor(absolute) : BoardFileLookupResult.Missing;

            // In the downloaded data - or nowhere, which on a case-sensitive disk can still be a
            // file spelled differently there.
            string? actual = this.ActualSpellingInDataRoot(path, again);

            if (actual is null)
                return located ? DiskFileLookup.AnswerFor(absolute) : BoardFileLookupResult.Missing;

            if (!string.Equals(actual, path, StringComparison.Ordinal))
                return new BoardFileLookupResult(BoardFileState.CaseDiffers, actual);

            return located ? DiskFileLookup.AnswerFor(absolute) : BoardFileLookupResult.Found;
        }

        // ###########################################################################################
        // A file found: Found - or Empty, holding no bytes (owner decision, 2026-11-02: "Refuse empty
        // files"), for the table to mark its cell. One more look at a file just looked for, once per file:
        // Found is kept for the life of the lookup, and an Empty answer is asked again, as every answer
        // that is not Found, so a good copy put there clears the cell.
        // ###########################################################################################
        private static BoardFileLookupResult AnswerFor(string absolute) =>
            SubmissionFileRules.HoldsNoBytes(absolute) ? BoardFileLookupResult.Empty : BoardFileLookupResult.Found;

        private bool IsUnderDataRoot(string absolute)
        {
            if (this.thisDataRoot.Length == 0)
                return false;

            string root = Path.GetFullPath(this.thisDataRoot).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;

            return Path.GetFullPath(absolute).StartsWith(root, StringComparison.OrdinalIgnoreCase);
        }

        // The path as the data root's real names spell it, matching each segment ignoring case -
        // null when some segment is not there at all. `again`: a path asked about before, whose
        // folders' listings are checked against their write time rather than trusted.
        private string? ActualSpellingInDataRoot(string path, bool again)
        {
            string current = this.thisDataRoot;
            var actual = new List<string>();

            foreach (string segment in path.Split('/', StringSplitOptions.RemoveEmptyEntries))
            {
                string[] listing = this.ListingOf(current, again);

                string? match = listing.FirstOrDefault(name => string.Equals(name, segment, StringComparison.Ordinal))
                    ?? listing.FirstOrDefault(name => string.Equals(name, segment, StringComparison.OrdinalIgnoreCase));

                if (match is null)
                    return null;

                actual.Add(match);
                current = Path.Combine(current, match);
            }

            return actual.Count == 0 ? null : string.Join('/', actual);
        }

        private string[] ListingOf(string folder, bool checkWritten)
        {
            bool known = this.thisListings.TryGetValue(folder, out (DateTime Written, DateTime ReadAt, string[] Names) cached);

            if (known && !checkWritten)
                return cached.Names;

            DateTime written = DiskFileLookup.WrittenAt(folder);

            // Unchanged AND read long enough after that write for an unchanged time to mean
            // unchanged entries - see WriteTimeResolution.
            if (known && cached.Written == written && cached.ReadAt - cached.Written >= DiskFileLookup.WriteTimeResolution)
                return cached.Names;

            DateTime readAt = DateTime.UtcNow;

            string[] names;

            try
            {
                names = Directory.Exists(folder)
                    ? Directory.EnumerateFileSystemEntries(folder).Select(entry => Path.GetFileName(entry)).ToArray()
                    : [];
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                names = [];
            }

            this.thisListings[folder] = (written, readAt, names);
            return names;
        }

        // When a folder's entries last changed - a file added or removed writes its folder. MinValue
        // for one that is not there or cannot be read.
        private static DateTime WrittenAt(string folder)
        {
            try
            {
                return Directory.Exists(folder) ? Directory.GetLastWriteTimeUtc(folder) : DateTime.MinValue;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return DateTime.MinValue;
            }
        }
    }
}
