using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // TabDrafts - THE BOARD'S DEEP CAPTURE SCREENS, MADE BEFORE SUBMIT (owner requests, 2026-12-08: "make the data used for the baseline
    // image as a hard requirement to download? Then it will always have at least a static image and how the graph/measurement looks like",
    // then "one JSON file per board for these deep captures without the full data"; CRT.Data's RecordingScreen, CRT.App's RecordingScreens).
    //
    // ONE FILE OF THE BOARD, RecordingScreen.FileName, holding the screen of every deep capture as its baseline's picture shows it: each
    // recording and view (a row's "Thumbnail view") once - taken from the file as the draft has it, else as the published board has it (an
    // update the draft was brought up to with captures of somebody else's), else drawn from its recording on this computer, off the UI
    // thread; a capture none of those has goes without - nothing here can draw it. An entry no baseline asks for is left out. The file is
    // copied into the draft under its name only when it says something else than the draft's does, and every baseline with a recording
    // names it in its "Recording screen" while the file holds its screen, else nothing - ONE step, saved at once (a file changed under the
    // name the rows cite already is taken in by a write of the draft as it is). So whoever downloads the board sees each capture as it
    // looks, its recording downloaded or not.
    // ###########################################################################################
    public partial class TabDrafts
    {
        internal async Task MakeRecordingScreensAsync(HardwareBoardEntry entry)
        {
            string draftFolder = DraftFolderLayout.GetBoardFolder(DraftManager.DraftsRoot, entry.ExcelDataFile);
            string dataRoot = DataManager.DataRoot;
            string waiting = AppConfig.ScopeCaptureWaitFolder;

            // What an editor still holds - a view typed into the table's cell, which the grid does not commit as Submit is pressed -
            // handed over first, on the UI thread, so the screens are made of the draft as it will be sent (code review loop,
            // 2026-12-09: handed over only by the step naming the screens, that capture found none and went out with nothing).
            DraftManager.Sessions.Find(DraftManager.DraftsRoot, entry.ExcelDataFile)?.CollectHeldChanges(DraftStepWording.DeepCapturePicturesComing);

            // The file as it is to be, and the screens in it - worked out off the UI thread.
            ScreensMade? made = await BusyOverlay.RunLocalAsync(this, CrtWaitWording.DrawingDeepCaptures, () => Task.Run(() =>
            {
                DraftSession? session = DraftManager.Sessions.Find(DraftManager.DraftsRoot, entry.ExcelDataFile)
                    ?? DraftManager.Sessions.Get(DraftManager.DraftsRoot, entry.ExcelDataFile);

                if (session is null)
                {
                    return null;
                }

                string? draftsFile = DraftFileResolver.Resolve(dataRoot, draftFolder, RecordingScreen.FileName, entry.ExcelDataFile);
                string? publishedFile = DraftFileResolver.Resolve(dataRoot, string.Empty, RecordingScreen.FileName, entry.ExcelDataFile);
                IReadOnlyList<RecordingScreenEntry>? draftsRead = RecordingScreens.ReadFile(draftsFile, out string draftsWhy);
                IReadOnlyList<RecordingScreenEntry>? publishedRead = RecordingScreens.ReadFile(publishedFile, out string publishedWhy);

                // ###########################################################################################
                // *** A FILE THERE THAT CANNOT BE READ IS NO FILE OF NONE (code review loop, round 2). *** It holds screens nothing here
                // can make again - somebody else's captures, whose recordings are not here; a later CRT's format; a file held for a
                // moment - and read as none, every such capture's screen was taken away in the step and published so. The board's
                // screens go as they are, and no step is taken.
                // ###########################################################################################
                if ((draftsRead is null && File.Exists(draftsFile)) || (publishedRead is null && File.Exists(publishedFile)))
                {
                    Logger.Warning(
                        $"The board's deep capture screens could not be read, so they are sent as they are - [{(draftsRead is null && File.Exists(draftsFile) ? draftsWhy : publishedWhy)}]");
                    return null;
                }

                IReadOnlyList<RecordingScreenEntry> drafts = draftsRead ?? [];
                IReadOnlyList<RecordingScreenEntry> published = publishedRead ?? [];

                var screens = new Dictionary<string, RecordingScreenEntry>(StringComparer.Ordinal);

                foreach (ComponentImageEntry row in session.Content.Board.ComponentImages.Where(row => !string.IsNullOrWhiteSpace(row.Recording)))
                {
                    string key = RecordingScreen.KeyOf(row.Recording, row.ThumbnailView);

                    if (screens.ContainsKey(key))
                    {
                        continue;
                    }

                    if ((RecordingScreen.Find(drafts, row.Recording, row.ThumbnailView) ?? RecordingScreen.Find(published, row.Recording, row.ThumbnailView)) is { } kept)
                    {
                        screens[key] = kept;
                        continue;
                    }

                    if (DraftFileResolver.Resolve(dataRoot, draftFolder, row.Recording.Trim(), entry.ExcelDataFile) is not { } path ||
                        RecordingTrace.ReadFile(path, out _) is not { } trace)
                    {
                        continue;
                    }

                    try
                    {
                        screens[key] = RecordingScreens.Make(trace, row.Recording, row.ThumbnailView);
                    }
                    catch (ArgumentException ex)
                    {
                        Logger.Warning($"Could not draw the screen of the deep capture [{row.Recording.Trim()}] - [{ex.Message}]");
                    }
                }

                // Written only when it says something else than the draft's file - the same screens are always the same bytes.
                string? written = null;

                if (screens.Count > 0)
                {
                    byte[] bytes = RecordingScreen.Write(screens.Values);

                    if (!TabDrafts.HoldsBytes(draftsFile, bytes))
                    {
                        try
                        {
                            Directory.CreateDirectory(waiting);
                            written = Path.Combine(waiting, $"{Guid.NewGuid():N}{Path.GetExtension(RecordingScreen.FileName)}");
                            File.WriteAllBytes(written, bytes);
                        }
                        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                        {
                            Logger.Warning($"Could not write the board's deep capture screens - [{ex.Message}]");
                            TabDrafts.DeleteQuietly(written);
                            written = null;
                            screens = drafts.ToDictionary(screen => RecordingScreen.KeyOf(screen.Recording, screen.View), StringComparer.Ordinal);
                        }
                    }
                }

                return new ScreensMade(new HashSet<string>(screens.Keys, StringComparer.Ordinal), written, screens.Count);
            }));

            if (made is null)
            {
                return;
            }

            DraftPickedFiles? copies = made.Written is null ? null : DraftPickedFiles.CopyInto(draftFolder, [(made.Written, RecordingScreen.FileName)]);
            bool fileCopied = copies?.Copied.Contains(RecordingScreen.FileName, StringComparer.OrdinalIgnoreCase) == true;

            try
            {
                // Not copied in: what the draft's file holds already is all that is there to name.
                IReadOnlySet<string> held = made.Written is null || fileCopied ? made.Keys : TabDrafts.KeysOfDraftsFile(dataRoot, draftFolder, entry.ExcelDataFile);

                DraftWorkbookEditOutcome outcome = await DraftEdits.ApplyAndSaveAsync(
                    entry.ExcelDataFile,
                    DraftStepWording.DeepCapturePictures(made.Count),
                    board => TabDrafts.WithScreens(board, held.Contains));

                // The rows named the file as they were: the draft written as it is takes the file in.
                if (outcome == DraftWorkbookEditOutcome.Saved && fileCopied && !await TabDrafts.TakenInAsync(entry.ExcelDataFile, draftFolder))
                {
                    outcome = DraftWorkbookEditOutcome.WriteFailed;
                }

                if (outcome == DraftWorkbookEditOutcome.Saved)
                {
                    copies?.Keep();
                }
                else
                {
                    copies?.TakeBack();
                }
            }
            finally
            {
                TabDrafts.DeleteQuietly(made.Written);
            }
        }

        // What was worked out before Submit: the recordings and views the file holds a screen of (RecordingScreen.KeyOf), the file
        // written where it says something new (null for none to copy in), and how many screens it holds.
        private sealed record ScreensMade(IReadOnlySet<string> Keys, string? Written, int Count);

        // ###########################################################################################
        // `board` with each baseline with a recording naming the board's deep capture screens while `holds` says they hold its screen (by
        // RecordingScreen.KeyOf), else nothing. The very same board when none changes.
        // ###########################################################################################
        internal static BoardData WithScreens(BoardData board, Func<string, bool> holds)
        {
            ArgumentNullException.ThrowIfNull(board);
            ArgumentNullException.ThrowIfNull(holds);

            bool changed = false;
            List<ComponentImageEntry> rows = board.ComponentImages
                .Select(row =>
                {
                    if (string.IsNullOrWhiteSpace(row.Recording))
                    {
                        return row;
                    }

                    string wanted = holds(RecordingScreen.KeyOf(row.Recording, row.ThumbnailView)) ? RecordingScreen.FileName : string.Empty;

                    if (string.Equals(row.RecordingScreen ?? string.Empty, wanted, StringComparison.Ordinal))
                    {
                        return row;
                    }

                    changed = true;
                    return row.WithRecordingScreen(wanted);
                })
                .ToList();

            return changed ? board.WithComponentSections(componentImages: rows) : board;
        }

        // Whether the file at `path` is those very bytes.
        private static bool HoldsBytes(string? path, byte[] bytes)
        {
            try
            {
                return path is not null && File.Exists(path) && new FileInfo(path).Length == bytes.Length && File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return false;
            }
        }

        // The screens the draft's file holds as it is - none for no file.
        private static IReadOnlySet<string> KeysOfDraftsFile(string dataRoot, string draftFolder, string excelDataFile) =>
            (RecordingScreens.ReadFile(DraftFileResolver.Resolve(dataRoot, draftFolder, RecordingScreen.FileName, excelDataFile), out _) ?? [])
                .Select(screen => RecordingScreen.KeyOf(screen.Recording, screen.View))
                .ToHashSet(StringComparer.Ordinal);

        // ###########################################################################################
        // The file copied in under the name the draft's rows named already: a write of the draft as it is lists it (DraftFiles.ListFor
        // takes a new file lying under its name) - unless the step's own save did, the copy taken in and gone from where it lay.
        // ###########################################################################################
        private static async Task<bool> TakenInAsync(string excelDataFile, string draftFolder)
        {
            if (!DraftFiles.TryArrivedPath(draftFolder, RecordingScreen.FileName, out string lying) || !File.Exists(lying))
            {
                return true;
            }

            return await DraftEdits.TakeInNewFilesAsync(excelDataFile);
        }

        private static void DeleteQuietly(string? path)
        {
            if (path is null)
            {
                return;
            }

            try
            {
                File.Delete(path);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Warning($"Could not delete [{path}] - [{ex.Message}]");
            }
        }
    }
}
