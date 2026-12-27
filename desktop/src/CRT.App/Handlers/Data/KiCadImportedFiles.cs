using System;
using System.Collections.Generic;
using System.IO;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // Copying a picked KiCad project into a draft's "KiCad data" folder, and the lines the "KiCad
    // data" panel (KiCadDataPanel) says about its files and net names.
    //
    // Removing one imported KiCad file is no longer done here: since CRT 4.0 a draft LISTS its files,
    // so the panel's "Remove" takes the name off the draft's list (DraftWorkbookStore.RemoveFiles), or
    // puts the published file back. TryRemove, which deleted the copy itself and the folders it left
    // empty, lost its last caller then (ec885015) and was deleted with its tests (code review,
    // 2026-12-07).
    // ###########################################################################################
    internal static class KiCadImportedFiles
    {
        // ###########################################################################################
        // Copies a picked KiCad project's files (KiCadRawFileScanner.Scan of `sourceFolder`) into
        // the draft's "KiCad data" folder, each at its path relative to the folder picked - so
        // "Pages/vic.kicad_sch" lands under Pages/ (KiCadRawFileScanner.RelativeDestinationFor).
        //
        // Overwrites on purpose, unlike an imported image: re-importing the folder is how a
        // contributor picks up a change made in KiCad, and the file name is the project's own.
        //
        // *** IT SAYS HOW MANY IT COPIED, NOT ONLY WHETHER IT FINISHED (code review, 2026-10-10). ***
        // A copy that stops part-way - one file locked - has still overwritten the files before it,
        // so the board on screen has to be read again when the window closes; reporting a plain
        // "failed" left it drawing the old project.
        // ###########################################################################################
        public static (int Copied, bool Complete) CopyIn(string sourceFolder, IReadOnlyList<string> sourceFiles, string destinationFolder)
        {
            int copied = 0;

            try
            {
                Directory.CreateDirectory(destinationFolder);

                foreach (string sourceFile in sourceFiles)
                {
                    string destination = Path.Combine(
                        destinationFolder,
                        KiCadRawFileScanner.RelativeDestinationFor(sourceFolder, sourceFile));

                    Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                    File.Copy(sourceFile, destination, overwrite: true);

                    copied++;
                }

                return (copied, true);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Failed to import KiCad data from [{sourceFolder}] after {copied} of {sourceFiles.Count} files - [{ex.Message}]");
                return (copied, false);
            }
        }

        // ###########################################################################################
        // The line above the KiCad data window's file list - how many files the draft imported itself,
        // or, with none, whether the board has KiCad data already (owner report, 2026-10-29: "No KiCad
        // data imported yet" on a board that HAS KiCad data - the published files are no import of the
        // draft's, so the list is empty, but the board is not without them).
        // ###########################################################################################
        public static string StateLine(int draftFiles, int publishedFiles) =>
            draftFiles switch
            {
                0 when publishedFiles == 1 => "The board has KiCad data already - 1 published KiCad file. Import a KiCad folder only to bring in a newer version of the project.",
                0 when publishedFiles > 1 => $"The board has KiCad data already - {publishedFiles} published KiCad files. Import a KiCad folder only to bring in a newer version of the project.",
                0 => "No KiCad data imported yet.",
                1 => "1 KiCad file imported:",
                _ => $"{draftFiles} KiCad files imported:",
            };

        // ###########################################################################################
        // What the KiCad data window's report was checked against, when it is more than the draft's
        // own files (code review, 2026-10-10). The report reads every KiCad file the Schematics tab
        // draws the board's traces from - the published board's too (KiCadRawFileScanner.ScanBoard)
        // - so it cannot call a component good that lights up nothing, or the other way round. With
        // only the draft's files it says nothing more: those are listed right above it.
        // ###########################################################################################
        public static string ReportSourceLine(int publishedFiles, int draftFiles) =>
            publishedFiles == 0
                ? string.Empty
                : draftFiles == 0
                    ? "Checked against the board's published KiCad data - your draft has none of its own yet."
                    : "Checked against the board's published KiCad data together with your draft's, as the \"Schematics\" tab draws them.";

        // ###########################################################################################
        // What the green badges of the window's net names are (owner request, 2026-10-29: "rename this
        // text to 'The 45 component in green are already used by an "Important signal"'") - NET NAMES,
        // not components: each badge is a KiCad net, so the sentence says so. Nothing with none in
        // green; a space in front, as it follows the intro. Moved here from the window (code review,
        // 2026-10-30) with the window's other lines.
        // ###########################################################################################
        public static string UsedNetNamesSentence(int usedCount) =>
            usedCount switch
            {
                <= 0 => string.Empty,
                1 => " The 1 net in green is already used by an important KiCad signal.",
                _ => $" The {usedCount.ToString(System.Globalization.CultureInfo.InvariantCulture)} nets in green are already used by an important KiCad signal.",
            };

        // ###########################################################################################
        // What the KiCad data window says after Remove. A file the published board has goes back to
        // the published one (code review, 2026-10-25 - DraftWorkbookStore.RemoveFiles), so that is
        // what it says; a file only the draft had is gone from it.
        // ###########################################################################################
        public static string RemovedLine(string relativePath, bool backToPublished) =>
            backToPublished
                ? $"Removed your copy of [{relativePath}] - the published file is used again. Your own KiCad project is not touched."
                : $"Removed [{relativePath}] from your draft. Your own KiCad project is not touched - import it again to get the file back.";
    }
}
