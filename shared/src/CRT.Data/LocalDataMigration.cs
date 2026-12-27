using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // TAKING OVER WHAT CRT 3.x LEFT ON THIS MACHINE, AT EVERY 4.0 LAUNCH (owner decision,
    // 2026-10-24: "I do expect you also will migrate all existing data").
    //
    // Three things of a user's own lived where CRT 4.0 no longer reads them:
    //
    //   - DRAFTS made by 3.x - Excel-era board folders in Drafts/ - are converted in place into 4.0
    //     drafts (DraftConversion). Tried at every launch until each is converted: a converted
    //     draft is passed over at once, and one that could not be converted yet (its workbook open
    //     somewhere, say) is tried again next time.
    //   - BOARDS a 3.x "_UserContribution" workbook listed - boards made the old way, kept in the
    //     3.x data folder - are copied into Drafts/ as a board folder put there by hand, ONCE each,
    //     for the import to take in as new boards (DraftFolderImport, which converts them). A board
    //     the 4.0 main file lists is published and is left; a board that has a draft folder already
    //     is left; and a board carried once is never carried again, even after its draft is
    //     discarded (the record, CarriedRecordFileName, in the drafts folder).
    //   - OSCILLOSCOPE MODELS added to the 3.x copy of the main workbook (OwnOscilloscopeModels),
    //     kept in a file of the user's own (OwnOscilloscopeFile).
    //
    // The 3.x data folder is only READ here. CRT.App sets it aside as "Data CRT 3" at the first 4.0
    // launch, so 4.0 keeps using "Data", and deletes it once StillToTakeOver says nothing in it is
    // still needed (owner request, 2026-11-22; DataFolders).
    // ###########################################################################################
    public static class LocalDataMigration
    {
        // In the drafts folder: the boards already carried in from "_UserContribution" workbooks.
        public const string CarriedRecordFileName = DraftFolderLayout.BookkeepingPrefix + "carried-from-3x.json";

        private const string UserContributionSuffix = "_UserContribution" + DataGenerationRules.WorkbookExtension;

        private static readonly JsonSerializerOptions RecordJson = new() { WriteIndented = true };

        // ###########################################################################################
        // Converts every Excel-era draft in `draftsRoot` (DraftConversion.Convert - the rest as
        // there). Answers each draft it did something with, or tried to: one already converted is
        // left out.
        // ###########################################################################################
        public static IReadOnlyList<(string BoardFolder, DraftConversionResult Result)> ConvertExcelDrafts(
            string draftsRoot,
            string oldDataRoot,
            string treeContentRoot,
            IReadOnlyCollection<string> boardIds)
        {
            var results = new List<(string, DraftConversionResult)>();

            if (string.IsNullOrWhiteSpace(draftsRoot) || !Directory.Exists(draftsRoot))
                return results;

            foreach (string folder in DraftFolderImport.EnumerateBoardFolders(draftsRoot))
            {
                if (!File.Exists(Path.Combine(folder, DraftFolderLayout.DraftMarkerFileName)))
                    continue;

                string boardId = string.Join('/', Path.GetRelativePath(draftsRoot, folder)
                    .Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries));

                DraftConversionResult result = DraftConversion.Convert(folder, boardId, oldDataRoot, treeContentRoot, boardIds);

                if (!result.AlreadyConverted)
                    results.Add((folder, result));
            }

            return results;
        }

        // ###########################################################################################
        // Copies the boards the "_UserContribution" workbooks in `oldDataRoot` list into
        // `draftsRoot` - see the header for which. Answers the board ids carried; `notes` says what
        // could not be. Each board is copied through a ".crt-" folder and moved into place whole,
        // so the import never sees half of one; its workbook, that workbook's JSON sidecar and every
        // other file of the board's folder travel - not another generation's workbook beside it,
        // which would make the folder two boards.
        // ###########################################################################################
        public static IReadOnlyList<string> CarryUserContributionBoards(
            string draftsRoot,
            string oldDataRoot,
            IReadOnlyCollection<string> listedBoardIds,
            List<string> notes)
        {
            ArgumentNullException.ThrowIfNull(notes);

            var carried = new List<string>();

            if (string.IsNullOrWhiteSpace(draftsRoot) || string.IsNullOrWhiteSpace(oldDataRoot) || !Directory.Exists(oldDataRoot))
                return carried;

            var listed = new HashSet<string>(listedBoardIds ?? [], StringComparer.OrdinalIgnoreCase);
            string recordPath = Path.Combine(draftsRoot, LocalDataMigration.CarriedRecordFileName);
            HashSet<string> record = LocalDataMigration.ReadRecord(recordPath);

            foreach (BoardToCarry board in LocalDataMigration.BoardsToCarry(draftsRoot, oldDataRoot, listed, record, notes, unreadable: null))
            {
                try
                {
                    LocalDataMigration.CopyBoardFolder(draftsRoot, board.Source, board.Target, board.WorkbookName);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    notes.Add($"[{board.BoardId}] could not be copied into the drafts folder ({ex.Message}) - tried again at the next start.");
                    continue;
                }

                record.Add(board.BoardId);
                carried.Add(board.BoardId);

                // After each, so a stop keeps what was done.
                LocalDataMigration.WriteRecord(recordPath, record);
            }

            return carried;
        }

        // ###########################################################################################
        // WHAT OF CRT 3's DATA FOLDER `oldDataRoot` IS STILL TO BE TAKEN OVER (owner request,
        // 2026-11-22: once CRT 3's "Data" folder is taken over, CRT 4 uses that folder again and the
        // old one goes - DataFolders) - one sentence each, empty when nothing is:
        //
        //   - a draft in `draftsRoot` not converted yet (DraftConversion.IsConverted) - its conversion
        //     reads the shared files the Excel-era draft cites from that folder;
        //   - a board folder in `draftsRoot` with a board workbook and no marker - put there by hand, or
        //     carried in from that folder - not taken in as a draft yet, for the same reason;
        //   - a board a "_UserContribution" workbook there lists that CarryUserContributionBoards would
        //     still carry in, by the very same walk (BoardsToCarry), and such a workbook it cannot read.
        //
        // The oscilloscope models a user added to 3.x's main workbook, and captures in that folder, are
        // CRT.App's to judge (OwnOscilloscopeFile's file, OscilloscopeCaptureRelocation).
        // ###########################################################################################
        public static IReadOnlyList<string> StillToTakeOver(
            string draftsRoot,
            string oldDataRoot,
            IReadOnlyCollection<string> listedBoardIds)
        {
            var left = new List<string>();

            if (string.IsNullOrWhiteSpace(oldDataRoot) || !Directory.Exists(oldDataRoot))
                return left;

            if (string.IsNullOrWhiteSpace(draftsRoot) || !Directory.Exists(draftsRoot))
            {
                left.Add("there is no drafts folder to take CRT 3's drafts and boards into");
                return left;
            }

            try
            {
                foreach (string folder in DraftFolderImport.EnumerateBoardFolders(draftsRoot))
                {
                    if (File.Exists(Path.Combine(folder, DraftFolderLayout.DraftMarkerFileName)))
                    {
                        if (!DraftConversion.IsConverted(folder))
                            left.Add($"the CRT 3 draft in [{folder}] is not converted yet");
                    }
                    else if (!File.Exists(Path.Combine(folder, DataTreeLayout.BoardFileName)) &&
                             DraftFolderImport.BoardWorkbooksIn(folder).Count > 0)
                    {
                        left.Add($"the board folder [{folder}] in the drafts folder is not taken in as a draft yet");
                    }
                }

                var listed = new HashSet<string>(listedBoardIds ?? [], StringComparer.OrdinalIgnoreCase);
                HashSet<string> record = LocalDataMigration.ReadRecord(Path.Combine(draftsRoot, LocalDataMigration.CarriedRecordFileName));
                var unreadable = new List<string>();
                var unusable = new List<string>();

                foreach (BoardToCarry board in LocalDataMigration.BoardsToCarry(draftsRoot, oldDataRoot, listed, record, notes: [], unreadable, unusable))
                    left.Add($"the board [{board.BoardId}] is not carried into the drafts folder yet");

                left.AddRange(unreadable.Select(workbook => $"[{workbook}] could not be read, so its boards are not carried into the drafts folder yet"));

                // *** A BOARD WHOSE FOLDER CRT CANNOT USE KEEPS THE FOLDER IT IS IN (code review loop,
                // 2026-12-17). *** It is never carried in, so nothing else would hold the folder - and
                // a board CRT 3 itself made under a name a stricter rule refuses since ("Aux .2", now
                // judged by its first dot as Windows judges it) went with the folder, deleted. Kept, it
                // stays where the user can still find it.
                left.AddRange(unusable.Select(row => $"the board {row} names a folder CRT cannot use, so it stays in CRT 3's data folder"));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                left.Add($"the drafts could not be looked through ({ex.Message})");
            }

            return left;
        }

        // One board a "_UserContribution" workbook lists that is still to be carried into the drafts folder.
        private sealed record BoardToCarry(string BoardId, string Source, string Target, string WorkbookName);

        // ###########################################################################################
        // Whether `oldDataRoot` holds the workbook of a board whose id CRT cannot use - its file name,
        // ANYWHERE in the folder, capitals ignored (code review loop, 2026-12-17, round 5: looked for
        // only at the folders the row names, a board whose folder the user renamed - the natural answer
        // to "names no board folder CRT can use" - held nothing, and the folder was deleted with it in
        // it). Every board workbook of CRT 3 is named after its board ("Data C64 250407.xlsx"), so one
        // of that name is the user's board, or a board kept on a doubt - never one in the folder of a
        // board the main file lists (`listed`), which is that board's own. FOUND BY WALKING THE FOLDER,
        // never by joining the id into a path: an id refused can say "..", or "\\host\share", and a path
        // made of it could lead anywhere; through no linked folder, as the folder's deletion does not
        // follow one either.
        // ###########################################################################################
        private static bool HoldsBoardWorkbook(string oldDataRoot, string excelDataFile, HashSet<string> listed)
        {
            string workbookName = (excelDataFile ?? string.Empty).Trim().Replace('\\', '/').Split('/')[^1].Trim();

            if (workbookName.Length == 0)
                return false;

            var everywhere = new EnumerationOptions
            {
                RecurseSubdirectories = true,
                AttributesToSkip = FileAttributes.ReparsePoint,
                IgnoreInaccessible = false,
            };

            try
            {
                // "*" and the name compared here: the name itself may hold "*" or "?", which a search
                // pattern would read as wildcards.
                return Directory.EnumerateFiles(oldDataRoot, "*", everywhere)
                    .Where(path => string.Equals(Path.GetFileName(path), workbookName, StringComparison.OrdinalIgnoreCase))
                    .Any(path => !listed.Contains(
                        Path.GetRelativePath(oldDataRoot, Path.GetDirectoryName(path) ?? oldDataRoot).Replace('\\', '/')));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Not looked through: kept, as a board there may be lost otherwise.
                return true;
            }
        }

        // ###########################################################################################
        // THE ONE WALK over the "_UserContribution" workbooks in `oldDataRoot`: every board still to be
        // carried in - not published (`listed`), not carried before (`record`), with no draft folder,
        // and its workbook in the folder. Why any other was passed over goes into `notes`, a workbook
        // that could not be read into `unreadable` too, and a row naming a folder CRT cannot use into
        // `unusable`, when given.
        // ###########################################################################################
        private static IEnumerable<BoardToCarry> BoardsToCarry(
            string draftsRoot,
            string oldDataRoot,
            HashSet<string> listed,
            HashSet<string> record,
            List<string> notes,
            List<string>? unreadable,
            List<string>? unusable = null)
        {
            foreach (string workbook in Directory.EnumerateFiles(oldDataRoot, "*" + LocalDataMigration.UserContributionSuffix)
                         .Where(path => path.EndsWith(LocalDataMigration.UserContributionSuffix, StringComparison.OrdinalIgnoreCase))
                         .Order(StringComparer.Ordinal))
            {
                if (!MasterListing.TryRead(workbook, out IReadOnlyList<MasterListingRow> rows, out string why))
                {
                    notes.Add($"[{Path.GetFileName(workbook)}] could not be read ({why}), so its boards were not carried over.");
                    unreadable?.Add(Path.GetFileName(workbook));
                    continue;
                }

                foreach (MasterListingRow row in rows)
                {
                    string boardId = BoardDescriptorRules.BoardIdFromExcelDataFile(row.ExcelDataFile);

                    if (listed.Contains(boardId) || record.Contains(boardId))
                        continue;

                    if (!BoardDescriptorRules.IsValidBoardId(boardId))
                    {
                        // Only a board that IS there holds CRT 3's folder (code review loop, 2026-12-17:
                        // any such row kept it for good, the board carried before or never there) - and
                        // the note says where it stays, so nobody takes the folder for empty.
                        bool there = LocalDataMigration.HoldsBoardWorkbook(oldDataRoot, row.ExcelDataFile, listed);

                        notes.Add(there
                            ? $"[{row.ExcelDataFile}] in [{Path.GetFileName(workbook)}] names no board folder CRT can use, so it was not carried over - the board stays in CRT 3's data folder, which is kept while the board is in it."
                            : $"[{row.ExcelDataFile}] in [{Path.GetFileName(workbook)}] names no board folder CRT can use, so it was not carried over.");

                        if (there)
                            unusable?.Add($"[{row.ExcelDataFile}] in [{Path.GetFileName(workbook)}]");

                        continue;
                    }

                    string target = Path.Combine(draftsRoot, boardId.Replace('/', Path.DirectorySeparatorChar));

                    if (Directory.Exists(target))
                    {
                        notes.Add($"[{boardId}] already has a draft folder, so the copy in the CRT 3 data folder was left where it is.");
                        continue;
                    }

                    string source = Path.Combine(oldDataRoot, boardId.Replace('/', Path.DirectorySeparatorChar));
                    string workbookName = Path.GetFileName(row.ExcelDataFile.Trim());

                    if (!File.Exists(Path.Combine(source, workbookName)))
                    {
                        notes.Add($"[{row.ExcelDataFile}] is not in the CRT 3 data folder, so [{boardId}] was not carried over.");
                        continue;
                    }

                    yield return new BoardToCarry(boardId, source, target, workbookName);
                }
            }
        }

        // ###########################################################################################
        // The oscilloscope models the user added to their copy of 3.x's main workbook (the newest
        // generation's, in `oldDataRoot`), measured against the published ones - none when there is
        // no such workbook. A sheet it cannot fully read is noted.
        // ###########################################################################################
        public static IReadOnlyList<MainDocument.OscilloscopeRow> OwnScopeModels(
            string oldDataRoot,
            IReadOnlyList<MainDocument.OscilloscopeRow> published,
            List<string> notes) =>
            LocalDataMigration.OwnScopeModels(oldDataRoot, published, notes, out _);

        // The same, saying whether the search was MADE (code review, 2026-10-25): false when 3.x's
        // workbook is there but could not be opened - held by another program, or broken - so
        // nothing says what the user's models are, and the search is to be made again next time.
        public static IReadOnlyList<MainDocument.OscilloscopeRow> OwnScopeModels(
            string oldDataRoot,
            IReadOnlyList<MainDocument.OscilloscopeRow> published,
            List<string> notes,
            out bool searched)
        {
            ArgumentNullException.ThrowIfNull(notes);

            searched = true;

            if (string.IsNullOrWhiteSpace(oldDataRoot) || !Directory.Exists(oldDataRoot) ||
                MasterListing.NewestMasterPath(oldDataRoot) is not string master)
            {
                return [];
            }

            var problems = new List<string>();
            IReadOnlyList<MainDocument.OscilloscopeRow> local = DataTreeConversion.ReadOscilloscopes(master, problems, out bool opened);

            notes.AddRange(problems.Select(problem => $"The oscilloscope sheet of [{Path.GetFileName(master)}]: {problem}"));

            searched = opened;

            return OwnOscilloscopeModels.Find(local, published ?? []);
        }

        private static void CopyBoardFolder(string draftsRoot, string source, string target, string workbookName)
        {
            string workbookSidecar = Path.ChangeExtension(workbookName, ".json");
            string staging = Path.Combine(draftsRoot, $"{DraftFolderLayout.BookkeepingPrefix}carrying-{Guid.NewGuid():N}");

            try
            {
                foreach (string path in Directory.EnumerateFiles(source, "*", SearchOption.AllDirectories))
                {
                    string relative = Path.GetRelativePath(source, path);
                    string name = Path.GetFileName(path);
                    bool atTop = !relative.Contains(Path.DirectorySeparatorChar) && !relative.Contains(Path.AltDirectorySeparatorChar);

                    if (name.StartsWith("~$", StringComparison.Ordinal))
                        continue;

                    // Another workbook of the folder - an older generation's - and its sidecar.
                    if (atTop &&
                        !string.Equals(name, workbookName, StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(name, workbookSidecar, StringComparison.OrdinalIgnoreCase) &&
                        (name.EndsWith(DataGenerationRules.WorkbookExtension, StringComparison.OrdinalIgnoreCase) ||
                         File.Exists(Path.Combine(source, Path.ChangeExtension(name, DataGenerationRules.WorkbookExtension)))))
                    {
                        continue;
                    }

                    string destination = Path.Combine(staging, relative);
                    Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                    File.Copy(path, destination);
                }

                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                Directory.Move(staging, target);
            }
            finally
            {
                if (Directory.Exists(staging))
                {
                    try
                    {
                        Directory.Delete(staging, recursive: true);
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        CrtLog.Warning($"Could not tidy away [{staging}] - [{ex.Message}]");
                    }
                }
            }
        }

        private static HashSet<string> ReadRecord(string path)
        {
            try
            {
                if (File.Exists(path) && JsonSerializer.Deserialize<List<string>>(File.ReadAllText(path)) is { } ids)
                    return new HashSet<string>(ids, StringComparer.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (ex is JsonException or IOException or UnauthorizedAccessException)
            {
                CrtLog.Warning($"Could not read [{path}] - [{ex.Message}]; the boards carried from CRT 3 are judged by their draft folders alone");
            }

            return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        }

        private static void WriteRecord(string path, HashSet<string> ids)
        {
            try
            {
                FileReplacer.Replace(path, temporary => File.WriteAllText(
                    temporary,
                    JsonSerializer.Serialize(ids.Order(StringComparer.OrdinalIgnoreCase).ToList(), LocalDataMigration.RecordJson)));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                CrtLog.Warning($"Could not write [{path}] - [{ex.Message}]");
            }
        }
    }

    // ###########################################################################################
    // THE USER'S OWN OSCILLOSCOPE MODELS - a file of their own beside the settings
    // (Classic-Repair-Toolbox.own-oscilloscopes.json), a main file holding only oscilloscopes
    // (DataTreeJson). CRT lists them after the published models.
    //
    // At the first 4.0 launch it is made from what the user added to 3.x's main workbook
    // (LocalDataMigration.OwnScopeModels) - EVEN WHEN THAT IS NOTHING: the file being there is what
    // says the search was made, so a model the user deletes later does not come back.
    //
    // *** BUT NOT WHEN THE SEARCH COULD NOT BE MADE (code review, 2026-10-25). *** 3.x's workbook held
    // open by another program, or broken, read as "no models", and the empty file then stopped every
    // later launch from looking - the user's own SCPI command sets were never carried over, and
    // nothing said so. Then nothing is written, and the search is made again at the next start.
    // ###########################################################################################
    public static class OwnOscilloscopeFile
    {
        public const string FileName = "Classic-Repair-Toolbox.own-oscilloscopes.json";

        // The models in the file at `path`, made first from 3.x's workbook in `oldDataRoot` when there
        // is no file yet. Empty for no path, and for a file that cannot be read (noted).
        public static IReadOnlyList<MainDocument.OscilloscopeRow> LoadOrFind(
            string path,
            string oldDataRoot,
            IReadOnlyList<MainDocument.OscilloscopeRow> published,
            List<string> notes) =>
            OwnOscilloscopeFile.LoadOrFind(path, oldDataRoot, published, notes, out _);

        // ###########################################################################################
        // The same, saying when the file must NOT be written this run, and why (code review,
        // 2026-10-29): it could not be read - written, it would replace models nobody could read with
        // the list held, which is none - or the search of 3.x's workbook could not be made, which a
        // file would end for good. Null when it may be written. The Oscilloscope tab's model editor
        // writes nothing while it is not null.
        // ###########################################################################################
        public const string NotReadText =
            "Your own oscilloscope models could not be read when CRT started, so CRT changes none of them until it can - nothing is lost. ";

        public static IReadOnlyList<MainDocument.OscilloscopeRow> LoadOrFind(
            string path,
            string oldDataRoot,
            IReadOnlyList<MainDocument.OscilloscopeRow> published,
            List<string> notes,
            out string? notWritable)
        {
            ArgumentNullException.ThrowIfNull(notes);

            notWritable = null;

            if (string.IsNullOrWhiteSpace(path))
                return [];

            if (!File.Exists(path))
            {
                IReadOnlyList<MainDocument.OscilloscopeRow> found = LocalDataMigration.OwnScopeModels(oldDataRoot, published, notes, out bool searched);

                if (!searched)
                {
                    notes.Add("Your own oscilloscope models from CRT 3 could not be read - looked for again at the next start.");
                    notWritable = OwnOscilloscopeFile.NotReadText +
                        "CRT 3's main data file, where they are, is open in another program or broken. Close it, and start CRT again.";
                    return found;
                }

                try
                {
                    OwnOscilloscopeFile.Write(path, found);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    notes.Add($"Your own oscilloscope models could not be kept in [{path}] ({ex.Message}) - looked for again at the next start.");
                }

                return found;
            }

            try
            {
                return DataTreeJson.ReadMain(File.ReadAllText(path)).Oscilloscopes;
            }
            catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException)
            {
                notes.Add($"Your own oscilloscope models in [{path}] could not be read ({ex.Message}).");
                notWritable = OwnOscilloscopeFile.NotReadText +
                    $"The file [{path}] could not be read ({ex.Message}). Put it right or move it away, and start CRT again.";
                return [];
            }
        }

        public static void Write(string path, IReadOnlyList<MainDocument.OscilloscopeRow> models)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);

            string text = DataTreeJson.Write(new MainDocument { Oscilloscopes = (models ?? []).ToList() });
            FileReplacer.Replace(path, temporary => File.WriteAllText(temporary, text, new System.Text.UTF8Encoding(false)));
        }
    }
}
