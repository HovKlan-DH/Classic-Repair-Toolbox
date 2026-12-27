using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // WHEN A LOCAL DRAFT HAS DONE ITS JOB AND SHOULD GO (owner request, 2026-09-23).
    //
    // *** THE HALF THAT WAS DESCRIBED BUT NEVER BUILT. *** TabDrafts' own header says a draft is
    // left alone on submit and "goes away when the work is actually published and the synced data
    // starts carrying it". The first sentence was implemented; the second never was, so
    // DraftManager.DiscardDraft had exactly one caller - the manual Discard button - and a
    // contributor whose work had shipped was left with a draft folder they had to remember to
    // clean up themselves. Reported after the first real publish.
    //
    // *** THE TEST IS EQUALITY WITH THE PUBLISHED BOARD, NOT THE SERVER'S SAY-SO. *** A state of
    // "published" is necessary but nowhere near sufficient, and treating it as sufficient would
    // be a silent data-loss bug:
    //
    //   - the sync that brings the published board down may not have run yet, so the local
    //     "published" copy can still be the OLD one;
    //   - the contributor may have kept working in the draft after submitting, and those edits
    //     have been published by nobody;
    //   - a partially-applied publish, or a maintainer who edited the submission before merging,
    //     means what shipped is not what was sent.
    //
    // In every one of those cases the draft still holds work that exists nowhere else. So the
    // question asked here is the only one that is actually safe: *is there anything in this draft
    // that the published board does not already say?* If the answer is no, the folder is a
    // duplicate of synced data and deleting it destroys nothing. If anything at all differs, the
    // draft stays and the contributor deals with it.
    //
    // *** A NEW BOARD'S DRAFT IS RETIRED LIKE ANY OTHER, ONCE CRT CAN SHOW THE PUBLISHED ONE
    // (owner request, 2026-09-25): "People will either not know they can/should remove this
    // or they forget, so better clean-up when we can." *** It used to be refused outright. What
    // protects it is the published copy: until the system is published, listed in the master
    // workbook and synced, there is no published workbook on this machine, IsRetirable answers no,
    // and the draft - the only copy - stays. CRT downloads a board workbook only once the master
    // lists it, so "the published workbook is here" also means "CRT lists the published board":
    // removing the draft can never make the contributor's board disappear from their CRT.
    //
    // PURE except for reading the two folders - workbooks, sidecars and files - which is what the
    // comparison IS. Nothing here deletes anything - the caller does that, so the decision can be
    // unit tested on its own.
    // ###########################################################################################
    public static class DraftRetirement
    {
        // ###########################################################################################
        // Has the server said this submission is actually LIVE?
        //
        // *** "approved" AND "accepted" DELIBERATELY DO NOT COUNT. *** Both are past the decision
        // and both show the contributor a cheerful green row, but neither means the data tree has
        // been written - an approved submission is still waiting to be published. Retiring a draft
        // at that point would delete the work before anything carried it, and the sync would then
        // bring down a board that still lacks the change.
        //
        // ###########################################################################################
        // *** ONLY PRODUCTION COUNTS - "merged" (BETA) NO LONGER DOES (owner decision,
        // 2026-09-27). *** "It will not remove anything from the user's Draft tab until the data has
        // been migrated to production." A submission in BETA can still be pushed back to the queue
        // by a maintainer, and a draft retired at the BETA stage was then gone from the
        // contributor's machine - the one copy they would correct it from. So a draft stays until
        // its work reaches the production data everyone downloads ("published").
        // ###########################################################################################
        public static bool IsPublishedState(string? state)
        {
            if (string.IsNullOrWhiteSpace(state))
            {
                return false;
            }

            return state.Trim().ToLowerInvariant() switch
            {
                "published" => true,

                // In BETA only - it can still be taken back out (see above).
                "merged" => false,

                // "returned" was merged and has been taken back OUT of BETA (code review,
                // 2026-09-27) - its work is in the published tree no longer, and the draft may be
                // the only copy the contributor has to correct it from.
                "returned" => false,

                _ => false
            };
        }

        // ###########################################################################################
        // Does this receipt count when finding a board's LATEST submission (FindRetirableDrafts)?
        //
        // *** NOT ONE THAT NEVER GOT ANYWHERE (code review, 2026-10-14). *** "The latest decides"
        // keeps a draft while later work may still be pushed back out of BETA. But a later send
        // that never finished ("uploading" - CRT keeps that receipt), whose upload window ran out
        // ("abandoned"), or that the contributor's own newer one replaced ("withdrawn") brings
        // nothing to any tree, now or later - and as the latest it kept a draft identical to the
        // stable source for ever, with nothing saying why. Nor does one the server no longer knows
        // (a 404 - the data reset, a deleted board), unless it was last seen IN BETA ("merged"),
        // where its work may still sit; a published one counts as published.
        //
        // Everything else decides as before: pending, sent back, approved, returned or rejected work
        // may exist in the draft alone.
        // ###########################################################################################
        internal static bool DecidesRetirement(SubmissionReceipt receipt)
        {
            string state = receipt.LastKnownState?.Trim().ToLowerInvariant() ?? string.Empty;

            if (state is "uploading" or "abandoned" or "withdrawn")
                return false;

            if (receipt.NotFoundUtc is not null)
                return state is "merged" || DraftRetirement.IsPublishedState(state);

            return true;
        }

        // ###########################################################################################
        // *** A DRAFT MADE AFTER THE DECIDING SUBMISSION WAS SENT HOLDS NONE OF ITS WORK (code review,
        // 2026-11-02). *** Equal to the published board proves nothing of it: a draft is a copy of the
        // published board, so one made later is equal until its first change. Opening a table, a
        // component or "KiCad: Files" makes one to look, and the next status check found it identical -
        // "published" was about a submission from before it existed - and deleted it under the table,
        // the pane or the KiCad panel. So such a draft is not the work that was published, the rule the
        // Drafts row's badge and a discard's report keep (SubmissionReceiptPresenter.LatestForBoard,
        // DraftDiscardContract). Whoever made it lets it go (TabDrafts.LetGoOfDraftMadeOnlyToLook).
        //
        // A marker that does not say when it was made, or a receipt that does not say when it was sent,
        // tells nothing: judged by what the draft holds, as before.
        // ###########################################################################################
        private static bool WasMadeAfter(DraftStatus? status, SubmissionReceipt receipt) =>
            status?.CreatedUtc is DateTimeOffset created &&
            receipt.SentUtc != default &&
            created > receipt.SentUtc;

        // ###########################################################################################
        // Is this draft now a duplicate of the published board, and therefore safe to delete?
        //
        // Returns false for every uncertainty - no draft, no published workbook, an unreadable
        // workbook on either side, or a draft-only board. Failing closed is the only acceptable
        // direction: the cost of keeping a redundant folder is that the contributor sees a stale
        // row, and the cost of deleting a live one is work that exists nowhere else.
        //
        // *** UNCACHED ON BOTH SIDES, deliberately. *** The contributor may have edited the draft
        // workbook in Excel since the application last read it, and a cached comparison could call
        // two boards identical on the strength of a copy taken before those edits - which is
        // exactly the deletion this method exists to prevent.
        //
        // *** ROWS ARE NOT THE WHOLE DRAFT (code review, 2026-09-25). *** A draft folder also holds
        // the KiCad calibrations (in the sidecar, where BoardData has no section for them) and the
        // bytes of every file it references. This used to compare rows alone, so a contributor who
        // re-calibrated a KiCad overlay, or replaced "Sheet1.png" with a corrected scan under the
        // same name, after submitting had that work deleted without being asked the moment the
        // published rows caught up. All three are now compared, and ALL must match.
        // ###########################################################################################
        public static bool IsRetirable(DraftStatus? status) => DraftRetirement.IsRetirable(status, out _);

        // `bytesToCome`: kept only because a file the published board lists has not reached the tree's
        // store yet - see StoredFilesMatchPublished, and why FindRetirableDrafts does not remember it.
        private static bool IsRetirable(DraftStatus? status, out bool bytesToCome)
        {
            bytesToCome = false;

            if (status is null)
            {
                return false;
            }

            // A NEW board is not refused here any more (2026-09-25): until it is published and
            // synced, the published-workbook check below keeps it, since there is nothing to
            // compare against. See the class header.
            if (string.IsNullOrWhiteSpace(status.WorkbookPath))
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(status.PublishedWorkbookPath)
                || !File.Exists(status.PublishedWorkbookPath))
            {
                // The publish may be real and the sync simply not have run yet. Keep the draft.
                return false;
            }

            // ###########################################################################################
            // *** A DRAFT THAT LOST ITS WORKBOOK (owner report, 2026-10-02; cases agreed with the
            // project owner). *** A discard that stopped part-way - the delete went in name order,
            // the workbook first - left the ZX Spectrum Issue 4B draft as a marker and three images.
            // This answered "no workbook, keep it" every time, so it was never retired and read as
            // "0 rows changed" with the drift bar up, for good. The order is fixed
            // (DraftWorkbookStore.Discard); this clears a draft already in that state.
            //
            // With no workbook there are no rows left to protect, so the question is the files alone,
            // and ALL of them: a left-behind highlights file is compared too, byte for byte with
            // stable's, since it can hold the contributor's own marking.
            // ###########################################################################################
            if (!File.Exists(status.WorkbookPath))
            {
                return DraftRetirement.FilesMatchPublished(status, workbookIsGone: true, out bytesToCome);
            }

            BoardData? draft = BoardDataReader.ReadWorkbookUncached(status.WorkbookPath);
            if (draft is null)
            {
                return false;
            }

            BoardData? published = BoardDataReader.ReadWorkbookUncached(status.PublishedWorkbookPath);
            if (published is null)
            {
                return false;
            }

            // The rows: does the draft say anything the published board does not? Comparing in this
            // direction (published as the base, draft as the proposal) is the same orientation the
            // Drafts tab's own "N rows changed" uses.
            if (BoardDataDiffer.CountChanges(published, draft) != 0)
            {
                return false;
            }

            // Rows in another order are work too (owner decision, 2026-10-30) - one that never
            // reached stable keeps its draft.
            if (BoardRowOrder.DiffersFrom(published, draft))
            {
                return false;
            }

            // And so is what it says about the board's regions (2026-11-01), and their colors (2026-11-11).
            if (BoardRegions.Differ(published, draft) || RegionColors.Differ(published, draft))
            {
                return false;
            }

            // The calibrations, which live only in the sidecar - compared through ReviewSummary,
            // the same comparison a maintainer is shown, so "unchanged" means one thing everywhere.
            if (!DraftRetirement.CalibrationsMatch(status, draft, published))
            {
                return false;
            }

            // And the bytes of every file the draft folder holds.
            return DraftRetirement.FilesMatchPublished(status, workbookIsGone: false, out bytesToCome);
        }

        // ###########################################################################################
        // Whether the draft's KiCad calibrations are exactly the published ones.
        // ###########################################################################################
        private static bool CalibrationsMatch(DraftStatus status, BoardData draft, BoardData published)
        {
            IReadOnlyList<KiCadCalibrationEntry> draftCalibrations =
                DraftBoardSource.CollectCalibrations(status.WorkbookPath, draft);

            IReadOnlyList<KiCadCalibrationEntry> publishedCalibrations =
                DraftBoardSource.CollectCalibrations(status.PublishedWorkbookPath, published);

            ReviewChangeSummary summary = ReviewSummary.Compare(
                published,
                draft,
                renames: null,
                publishedCalibrations: publishedCalibrations,
                submittedCalibrations: draftCalibrations);

            return summary.Sections
                .Where(section => string.Equals(section.Section, ReviewSummary.SectionKiCadCalibrations, StringComparison.Ordinal))
                .All(section => !section.HasChanges);
        }

        // ###########################################################################################
        // Whether every file in the draft folder exists in the published folder with the SAME
        // BYTES.
        //
        // A file with no published counterpart - a new image dropped in, an Excel lock file
        // because the workbook is open right now - fails it, which is the safe direction: a lock
        // file means the draft is in use, and a file nobody has published yet is exactly the work
        // this check exists to protect.
        //
        // The workbook and its sidecar are skipped here: their CONTENT has already been compared
        // above, and comparing their bytes would fail on nothing more than a different writer's
        // formatting. The draft marker is local bookkeeping and never published.
        //
        // workbookIsGone: a draft whose workbook a stopped discard removed (see IsRetirable). Its
        // content was never compared, so a sidecar left behind is compared here, byte for byte
        // with the published board's own - found by the published WORKBOOK's name, which for a new
        // board differs from the draft's.
        // ###########################################################################################
        private static bool FilesMatchPublished(DraftStatus status, bool workbookIsGone, out bool bytesToCome)
        {
            bytesToCome = false;

            string? draftFolder = Path.GetDirectoryName(status.WorkbookPath);
            string? publishedFolder = Path.GetDirectoryName(status.PublishedWorkbookPath);

            if (string.IsNullOrWhiteSpace(draftFolder) || string.IsNullOrWhiteSpace(publishedFolder)
                || !Directory.Exists(draftFolder))
            {
                return false;
            }

            if (DataTreeLayout.IsBoardFile(status.PublishedWorkbookPath))
            {
                return DraftRetirement.StoredFilesMatchPublished(status, draftFolder, out bytesToCome);
            }

            string draftSidecar = BoardComponentHighlightStorage.GetJsonPath(status.WorkbookPath);

            try
            {
                foreach (string draftFile in Directory.EnumerateFiles(draftFolder, "*", SearchOption.AllDirectories))
                {
                    if (DraftRetirement.SamePath(draftFile, status.WorkbookPath)
                        || DraftFolderLayout.IsDraftOnlyFile(draftFile))
                    {
                        continue;
                    }

                    if (DraftRetirement.SamePath(draftFile, draftSidecar))
                    {
                        if (workbookIsGone
                            && !DraftRetirement.SameBytes(draftFile, BoardComponentHighlightStorage.GetJsonPath(status.PublishedWorkbookPath)))
                        {
                            return false;
                        }

                        continue;
                    }

                    string relative = Path.GetRelativePath(draftFolder, draftFile);
                    string publishedFile = DraftRetirement.PublishedCounterpart(status, publishedFolder, relative);

                    if (!DraftRetirement.SameBytes(draftFile, publishedFile))
                    {
                        return false;
                    }
                }

                return true;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // A file that cannot be read might hold anything. Keep the draft.
                CrtLog.Warning($"Could not compare the draft files for [{status.BoardKey}] - [{ex.Message}]");
                return false;
            }
        }

        // ###########################################################################################
        // The same question for a CRT 4.0 draft (2026-10-24): is every file in its folder the
        // published board's? Its store's bytes ("Files/<ab>/<sha>.<ext>") must be in the tree's
        // store - that is, published; a file lying in the folder under its name, not yet taken in
        // (DraftFiles), must be the published board's file of that name, byte for byte. The board
        // file was compared by content above (or is gone, and holds nothing more), and CRT's own
        // bookkeeping - the marker, the base, the Excel-era originals a conversion set aside - is
        // never published.
        //
        // *** STORED BYTES THE DRAFT'S BOARD FILE DOES NOT LIST ARE NO WORK (code review, 2026-10-26).
        // *** The draft held in memory keeps a dropped file's bytes while its undo could bring the
        // row back (DraftFileMemory), and the next run's first save tidies them - a run that ended
        // without one kept a published draft for good. A draft that lost its board file lists
        // nothing, so there every stored file still counts.
        //
        // *** AND WHAT IT LISTS MUST BE THE PUBLISHED BOARD'S, NAME AND CHECKSUM (code review, 2026-11-02).
        // *** The tree's store is every board's, so bytes found there say nothing of THIS board: a KiCad
        // file imported after the last submission, or a file replaced under its name, with bytes another
        // board lists, changed no row and "matched" - and the draft holding it was deleted. Only that way
        // round: a file the published board has and the draft does not is nothing the draft holds (the
        // list follows the rows, which were compared, and a KiCad file removed goes back to the published
        // one - DraftWorkbookStore.RemoveFiles).
        //
        // `bytesToCome`: the draft is kept only because a file the published board LISTS is not in the
        // tree's store - a download not finished, or a sync that failed part-way. That ends by itself.
        // Bytes the published board names nowhere are the contributor's own, and no download brings them.
        //
        // *** A RECORDING OPTED OUT OF NEVER ARRIVES (2026-12-02) ***, so the draft's own copy answers for it: its checksum,
        // worked out from its bytes, is the one the published board lists (IsThePublishedRecording).
        // ###########################################################################################
        private static bool StoredFilesMatchPublished(DraftStatus status, string draftFolder, out bool bytesToCome)
        {
            bytesToCome = false;

            string treeRoot = DraftRetirement.TreeRootOf(status);
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? published = DraftFiles.ListedIn(status.PublishedWorkbookPath);

            if (treeRoot.Length == 0 || published is null)
            {
                return false;
            }

            HashSet<string>? draftListed = null;

            if (File.Exists(status.WorkbookPath))
            {
                // A board file that cannot be read might list anything. Keep the draft.
                if (DraftFiles.ListedIn(status.WorkbookPath) is not { } draftFiles)
                {
                    return false;
                }

                bool listsThePublishedFiles = draftFiles.Values.All(file =>
                    published.TryGetValue(file.Name, out BoardDocument.StoredFileRow? theirs) &&
                    string.Equals(theirs.Sha256, file.Sha256, StringComparison.OrdinalIgnoreCase));

                if (!listsThePublishedFiles)
                {
                    return false;
                }

                draftListed = DraftFiles.StoredPaths(draftFolder, draftFiles.Values);
            }

            try
            {
                foreach (string draftFile in Directory.EnumerateFiles(draftFolder, "*", SearchOption.AllDirectories))
                {
                    string relative = Path.GetRelativePath(draftFolder, draftFile).Replace('\\', '/');
                    bool stored = relative.StartsWith(DataTreeLayout.FilesFolder + "/", StringComparison.OrdinalIgnoreCase);

                    if (DraftRetirement.SamePath(draftFile, status.WorkbookPath)
                        || DraftFolderLayout.IsDraftOnlyFile(draftFile)
                        || DraftFolderLayout.IsInBookkeepingFolder(relative)
                        || (stored && draftListed is not null && !draftListed.Contains(Path.GetFullPath(draftFile))))
                    {
                        continue;
                    }

                    string publishedFile = stored
                        ? Path.Combine(treeRoot, relative.Replace('/', Path.DirectorySeparatorChar))
                        : published.TryGetValue(relative, out BoardDocument.StoredFileRow? listed) && DataTreeLayout.IsSha256(listed.Sha256)
                            ? Path.Combine(treeRoot, DataTreeLayout.StoredFilePath(listed.Sha256, listed.Name).Replace('/', Path.DirectorySeparatorChar))
                            : string.Empty;

                    if (publishedFile.Length > 0 && DraftRetirement.IsThePublishedRecording(draftFile, publishedFile, published.Values))
                    {
                        continue;
                    }

                    if (publishedFile.Length == 0 || !DraftRetirement.SameBytes(draftFile, publishedFile))
                    {
                        bytesToCome = publishedFile.Length > 0
                            && !File.Exists(publishedFile)
                            && DraftFiles.StoredPaths(treeRoot, published.Values).Contains(Path.GetFullPath(publishedFile));

                        return false;
                    }
                }

                return true;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // A file that cannot be read might hold anything. Keep the draft.
                CrtLog.Warning($"Could not compare the draft files for [{status.BoardKey}] - [{ex.Message}]");
                return false;
            }
        }

        // The 4.0 tree the published board file sits in: its path less the board's own
        // "<id>/board.json" - "" when the two do not line up.
        private static string TreeRootOf(DraftStatus status)
        {
            string boardFile = DataTreeLayout.BoardFileFor(status.BoardKey).Replace('/', Path.DirectorySeparatorChar);
            string published = Path.GetFullPath(status.PublishedWorkbookPath);

            if (boardFile.Length == 0 || !published.EndsWith(Path.DirectorySeparatorChar + boardFile, StringComparison.OrdinalIgnoreCase))
            {
                return string.Empty;
            }

            return published[..^(boardFile.Length + 1)];
        }

        // ###########################################################################################
        // Where a draft file is published. The board's own files sit in the board's published
        // folder; a SHARED file the contributor attached sits in the draft under its whole path
        // (DraftFileResolver.BuildDraftFileDestination) and is published in that shared folder,
        // from the data root - comparing it with a copy inside the board's folder could never
        // match, and the draft would never be retired (2026-09-25).
        // ###########################################################################################
        private static string PublishedCounterpart(DraftStatus status, string publishedFolder, string relative)
        {
            string[] board = status.BoardKey.Split('/', StringSplitOptions.RemoveEmptyEntries);
            string path = relative.Replace(Path.DirectorySeparatorChar, '/');

            SubmissionFileScope scope = board.Length > 1
                ? SubmissionFileScopes.Classify(board[0], hardware: null, board: null, path)
                : SubmissionFileScope.Foreign;

            if (scope is not (SubmissionFileScope.ManufacturerShared or SubmissionFileScope.GenericShared))
                return Path.Combine(publishedFolder, relative);

            // The data root is the published folder minus the board's own folder segments.
            string dataRoot = publishedFolder;

            for (int i = 0; i < board.Length - 1; i++)
                dataRoot = Path.GetDirectoryName(dataRoot) ?? dataRoot;

            return Path.Combine(dataRoot, relative);
        }

        private static bool SamePath(string a, string b) =>
            string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);

        // Whether `draftFile` is a recording the published board lists, its bytes not on this computer.
        private static bool IsThePublishedRecording(string draftFile, string publishedFile, IEnumerable<BoardDocument.StoredFileRow> published) =>
            OscilloscopeRecording.IsRecording(draftFile)
            && !File.Exists(publishedFile)
            && DataTreeLayout.Sha256Of(draftFile) is { } sha
            && published.Any(file => OscilloscopeRecording.IsRecording(file.Name) && string.Equals(file.Sha256, sha, StringComparison.OrdinalIgnoreCase));

        private static bool SameBytes(string first, string second)
        {
            var firstInfo = new FileInfo(first);
            var secondInfo = new FileInfo(second);

            if (!secondInfo.Exists || firstInfo.Length != secondInfo.Length)
            {
                return false;
            }

            const int BufferSize = 64 * 1024;

            using FileStream a = new(first, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, BufferSize);
            using FileStream b = new(second, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, BufferSize);

            byte[] bufferA = new byte[BufferSize];
            byte[] bufferB = new byte[BufferSize];

            while (true)
            {
                int readA = a.ReadAtLeast(bufferA, BufferSize, throwOnEndOfStream: false);
                int readB = b.ReadAtLeast(bufferB, BufferSize, throwOnEndOfStream: false);

                if (readA != readB)
                {
                    return false;
                }

                if (readA == 0)
                {
                    return true;
                }

                if (!bufferA.AsSpan(0, readA).SequenceEqual(bufferB.AsSpan(0, readB)))
                {
                    return false;
                }
            }
        }

        // ###########################################################################################
        // A cheap fingerprint of everything in a draft folder: each file's relative path, length
        // and last-write time, hashed together.
        //
        // *** WHY IT EXISTS: THE CHECK AND THE DELETE ARE NOT AT THE SAME MOMENT. *** The
        // comparison parses two workbooks and reads every file, so it runs off the UI thread and
        // takes a while - long enough for the contributor to save an edit into that very draft
        // before the delete runs. Taken BEFORE the comparison and taken again just before the
        // delete, any write in between shows up as a different stamp and the draft is kept.
        // ###########################################################################################
        public static string FolderStamp(string? folder) => DraftRetirement.FolderStamp(folder, out _);

        // ###########################################################################################
        // The same, and whether every file in it has SETTLED (StampSettling) - a cache keyed by the
        // stamp trusts it only then (code review, 2026-10-13: two same-length writes inside one
        // clock tick share a stamp).
        //
        // *** ONE DIRECTORY LISTING, NOT ONE LOOKUP PER FILE (code review, 2026-10-13). *** The
        // Drafts tab takes this for every draft each time CRT's window comes to the front, on the UI
        // thread. DirectoryInfo hands back each file's length and write time from the listing itself;
        // a FileInfo made per path asked the file system again for every file.
        // ###########################################################################################
        public static string FolderStamp(string? folder, out bool settled)
        {
            settled = true;

            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
            {
                return string.Empty;
            }

            try
            {
                var builder = new StringBuilder();
                DateTime newest = DateTime.MinValue;

                foreach (FileInfo info in new DirectoryInfo(folder)
                             .EnumerateFiles("*", SearchOption.AllDirectories)
                             .OrderBy(file => file.FullName, StringComparer.Ordinal))
                {
                    DateTime written = info.LastWriteTimeUtc;

                    if (written > newest)
                        newest = written;

                    builder
                        .Append(Path.GetRelativePath(folder, info.FullName)).Append('|')
                        .Append(info.Length).Append('|')
                        .Append(written.Ticks).Append('\n');
                }

                settled = StampSettling.IsSettled(newest);

                return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(builder.ToString())));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Never equal to a real stamp, so an unreadable folder is never deleted.
                settled = false;
                return Guid.NewGuid().ToString("N");
            }
        }

        // ###########################################################################################
        // Whether a draft found retirable is still exactly as it was when the check began - the
        // last thing to ask before deleting it. See FolderStamp.
        // ###########################################################################################
        public static bool IsUnchangedSince(RetirableDraft draft)
        {
            ArgumentNullException.ThrowIfNull(draft);

            return draft.Stamp.Length > 0
                && string.Equals(DraftRetirement.FolderStamp(draft.Folder), draft.Stamp, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // The boards whose drafts have shipped and can now be removed.
        //
        // Takes the receipts so the caller does not have to pair them with drafts itself, and
        // returns board keys rather than performing the deletion, so the rule stays testable with
        // no filesystem writes.
        //
        // A board is named at most ONCE even when several of its submissions are published, which
        // is ordinary: a contributor who submits, gets published, edits again and submits again
        // has two published receipts for one board.
        // ###########################################################################################
        // Drafts judged "keep", by folder, with the stamps they were judged at (see FindRetirableDrafts).
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> KeptVerdicts =
            new(StringComparer.OrdinalIgnoreCase);

        private static int comparisons;

        // How many full comparisons the search has run - for tests of the remembered verdicts.
        internal static int ComparisonsForTests => Volatile.Read(ref DraftRetirement.comparisons);

        public static IReadOnlyList<string> FindRetirableBoards(
            IEnumerable<SubmissionReceipt>? receipts,
            Func<string, DraftStatus?> resolveStatus) =>
            DraftRetirement.FindRetirableDrafts(receipts, resolveStatus)
                .Select(draft => draft.ExcelDataFile)
                .ToList();

        // ###########################################################################################
        // THE SEARCH THE APPLICATION RUNS: receipts name their board by id, and each is matched
        // to its board's workbook among `excelDataFiles` (the boards the app knows) - see
        // DraftStatusReader.ResolveForBoard. The caller passes values, so no key translation is
        // left at the call site to get wrong; that translation being wrong is why no draft was ever
        // retired until 2026-09-25.
        // ###########################################################################################
        public static IReadOnlyList<RetirableDraft> FindRetirableDrafts(
            IEnumerable<SubmissionReceipt>? receipts,
            string dataRoot,
            string draftsRoot,
            IEnumerable<string>? excelDataFiles)
        {
            List<string> known = (excelDataFiles ?? []).ToList();

            return DraftRetirement.FindRetirableDrafts(
                receipts,
                boardId => DraftStatusReader.ResolveForBoard(dataRoot, draftsRoot, boardId, known));
        }

        // ###########################################################################################
        // The same search, carrying what the caller needs to delete SAFELY: the folder, and its
        // stamp taken BEFORE the comparison ran - see FolderStamp and IsUnchangedSince.
        // ###########################################################################################
        public static IReadOnlyList<RetirableDraft> FindRetirableDrafts(
            IEnumerable<SubmissionReceipt>? receipts,
            Func<string, DraftStatus?> resolveStatus)
        {
            ArgumentNullException.ThrowIfNull(resolveStatus);

            var retirable = new List<RetirableDraft>();

            if (receipts is null)
            {
                return retirable;
            }

            // ###########################################################################################
            // *** THE BOARD'S LATEST SUBMISSION DECIDES (code review, 2026-10-13). *** An earlier
            // published submission is not enough: with the BETA source selected the local copy IS
            // BETA's, so a draft whose LATER work was approved into BETA matched it - and was deleted,
            // leaving nothing to correct from when that work was pushed back. Latest by when it was
            // sent, then by the server's (sequential) id - among the receipts that can still bring work
            // to a data tree (DecidesRetirement): a later send that never got anywhere does not hold
            // a finished draft back.
            // ###########################################################################################
            IEnumerable<SubmissionReceipt> latestPerBoard = receipts
                .Where(receipt => receipt is not null && !string.IsNullOrWhiteSpace(receipt.BoardId))
                .Where(DraftRetirement.DecidesRetirement)
                .GroupBy(receipt => receipt.BoardId, StringComparer.OrdinalIgnoreCase)
                .Select(board => board
                    .OrderByDescending(receipt => receipt.SentUtc)
                    .ThenByDescending(receipt => receipt.SubmissionId)
                    .First());

            foreach (SubmissionReceipt receipt in latestPerBoard)
            {
                if (!DraftRetirement.IsPublishedState(receipt.LastKnownState))
                {
                    continue;
                }

                DraftStatus? status = resolveStatus(receipt.BoardId);

                // Asked of the receipt, so never remembered as a "keep" below: a later submission of
                // this very draft changes the answer with nothing in either folder moved.
                if (DraftRetirement.WasMadeAfter(status, receipt))
                {
                    continue;
                }

                string folder = Path.GetDirectoryName(status?.WorkbookPath ?? string.Empty) ?? string.Empty;

                // BEFORE the comparison, so an edit made while it runs changes the stamp.
                string stamp = DraftRetirement.FolderStamp(folder, out bool draftSettled);

                // ###########################################################################################
                // *** A "KEEP" IS REMEMBERED UNTIL SOMETHING MOVED (code review, 2026-10-13). *** This
                // runs after every minute check, and a published draft that still differs (the
                // contributor kept working) was compared again each time - two workbook parses and a
                // byte compare of every file. The verdict is kept against the draft folder's stamp and
                // the published folder's; a change to either - an edit, a sync - compares afresh. A
                // "retire" is never remembered: it is acted on, after IsUnchangedSince.
                // ###########################################################################################
                string verdictStamp = stamp + "|" + DraftRetirement.FolderStamp(Path.GetDirectoryName(status?.PublishedWorkbookPath ?? string.Empty), out bool publishedSettled);

                // A verdict is reused only for folders whose writes have settled (StampSettling).
                if (draftSettled && publishedSettled &&
                    folder.Length > 0 &&
                    DraftRetirement.KeptVerdicts.TryGetValue(folder, out string? kept) &&
                    string.Equals(kept, verdictStamp, StringComparison.Ordinal))
                {
                    continue;
                }

                Interlocked.Increment(ref DraftRetirement.comparisons);

                // Carries the draft's WORKBOOK key, not the receipt's board id: everything that
                // follows - the unsaved-edits guard, the delete, the cache clear - is keyed by it.
                if (DraftRetirement.IsRetirable(status, out bool bytesToCome))
                {
                    DraftRetirement.KeptVerdicts.TryRemove(folder, out _);
                    retirable.Add(new RetirableDraft(status!.BoardKey, folder, stamp));
                }
                else if (bytesToCome)
                {
                    // ###########################################################################################
                    // *** BYTES ON THEIR WAY ARE NO VERDICT (code review, 2026-11-02). *** The tree's store is
                    // in neither folder stamped above, so when they arrived nothing had moved, and the keep
                    // held the draft until the next launch - through the check right after the sync too. The
                    // saving stands: a draft that still differs (rows, order, calibrations, its list) is kept
                    // before its files are looked at and remembered as ever, and this one ends with the sync.
                    // ###########################################################################################
                    DraftRetirement.KeptVerdicts.TryRemove(folder, out _);
                }
                else if (folder.Length > 0)
                {
                    DraftRetirement.KeptVerdicts[folder] = verdictStamp;
                }
            }

            return retirable;
        }
    }

    // ###########################################################################################
    // One draft found safe to retire: its board's workbook path ("Commodore/C64/250407/Data C64
    // 250407 v2.0.0.xlsx" - the key DraftManager, the table editor and the board cache all use), its
    // folder, and the folder's stamp from before the comparison. The caller deletes it only if
    // IsUnchangedSince still holds.
    // ###########################################################################################
    public sealed record RetirableDraft(string ExcelDataFile, string Folder, string Stamp);
}
