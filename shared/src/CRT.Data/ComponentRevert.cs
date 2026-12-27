using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // ONE COMPONENT BACK TO ITS PUBLISHED VALUES (CRT 4.0 step 1, 2026-10-25 - the plan: "Each way of
    // throwing work away says what it covers: Undo - one step. Undo changes to IC1 - one component,
    // back to its published values. Discard draft - everything").
    //
    // Every row of the component - its rows in every region, its pictures and scope baselines, its
    // marks on the schematics, its files and links, its pins and replacement parts - is replaced by
    // the published board's rows of
    // it; a component the published board does not have goes altogether. A component the draft
    // RELABELLED (ComponentRelabel, the rule its highlights follow) goes back under its old label,
    // so "Undo changes to U08" brings U8 back. The rest of the draft is left exactly as it is.
    //
    // The rows go back WHERE THEY WERE: in place of the draft's rows of the component, or - when the
    // draft removed it - after the row the published board has before them; and a row of it that did
    // not stand with the one before it, after the row it stood after (code review, 2026-11-01). Order
    // is a change (BoardRowOrder), so a component put back anywhere else reads as moved - in "Review
    // changes", with nothing there to take it back. Its pictures and scope baselines go back each among
    // their own kind: a board file holds the pictures first and the baselines after them.
    //
    // A FILE OF THE COMPONENT REPLACED UNDER ITS OWN NAME goes back too (code review, 2026-10-26) -
    // not by the rows, which name it the same, but by the draft's list of files, which the caller
    // puts back after the rows (ReplacedFiles names them; DraftEdits.PutBackPublishedFilesAsync).
    // That part is a write of the file list, so the draft's Undo takes back the rows and not it.
    //
    // Pure: two boards in, a board out. One undoable step in the draft (DraftEdits).
    // ###########################################################################################
    public static class ComponentRevert
    {
        // ###########################################################################################
        // Whether `label` differs from the published board at all - the "Undo changes to" button is
        // only offered then. With the two board files' lists (`publishedFiles`, `draftFiles`), a file
        // of the component replaced under its own name is a change too (ReplacedFiles).
        // ###########################################################################################
        public static bool HasChanges(
            BoardData draft,
            BoardData? published,
            string? label,
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? publishedFiles = null,
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? draftFiles = null)
        {
            ArgumentNullException.ThrowIfNull(draft);

            BoardData reverted = ComponentRevert.ToPublished(draft, published, label);

            return BoardDataDiffer.Compare(draft, reverted).Count > 0 ||
                   ComponentRevert.OwnRowsReordered(draft, reverted, label) ||
                   ComponentRevert.ReplacedFiles(draft, published, label, publishedFiles, draftFiles).Count > 0;
        }

        // ###########################################################################################
        // `draft` with the component's rows as published (ToPublished) - or null when they already
        // read as published: nothing to undo in them, and no empty step in the draft's history. A
        // file replaced under its own name may still be (ReplacedFiles).
        // ###########################################################################################
        public static BoardData? RowsToPublished(BoardData draft, BoardData? published, string? label)
        {
            ArgumentNullException.ThrowIfNull(draft);

            BoardData reverted = ComponentRevert.ToPublished(draft, published, label);

            return ReferenceEquals(reverted, draft) ||
                   (BoardDataDiffer.Compare(draft, reverted).Count == 0 && !ComponentRevert.OwnRowsReordered(draft, reverted, label))
                ? null
                : reverted;
        }

        // ###########################################################################################
        // Its own rows in another order than published (code review, 2026-11-02): the differ counts no
        // row for it, and Submit and "Review changes" count it a change (BoardRowOrder) - with no "Draft"
        // and nothing here to take it back. Only moved past another component is no change of THIS one.
        // ###########################################################################################
        private static bool OwnRowsReordered(BoardData draft, BoardData reverted, string? label) =>
            BoardRowOrder.ComponentReordered(reverted, draft, label);

        // ###########################################################################################
        // THE COMPONENT'S FILES THE DRAFT REPLACED UNDER THEIR OWN NAMES (code review, 2026-10-26):
        // cited by its rows as published - a relabelled component's, its old label's - and listed by
        // the draft (`draftFiles`) with other bytes than the published board lists (`publishedFiles`).
        // The rows alone are then no change, so "Undo changes to" was not offered - and when it was,
        // it put the rows back and left the replaced bytes in the draft and its next submission. Put
        // back by the draft's file list (DraftWorkbookStore.RemoveFiles: a name the published board
        // has goes back to the published one). None without both lists or a published board.
        //
        // *** ONLY WHAT IS THIS COMPONENT'S ALONE (code review, 2026-11-02). *** A file U9's rows or the
        // board's own still cite in the draft stays out of it: put back, U9's copy went with U8's - the
        // draft's bytes deleted, and no Undo brings a write of the file list back. So it is no change of
        // U8 either; "Review changes" says it for the board (DraftChangeSummary).
        // ###########################################################################################
        public static List<string> ReplacedFiles(
            BoardData draft,
            BoardData? published,
            string? label,
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? publishedFiles,
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? draftFiles)
        {
            ArgumentNullException.ThrowIfNull(draft);

            string wanted = label?.Trim() ?? string.Empty;

            if (wanted.Length == 0 || published is null || publishedFiles is null || draftFiles is null)
                return [];

            HashSet<string> labels = ComponentRevert.LabelsOf(draft, published, wanted);
            bool Of(string? rowLabel) => labels.Contains((rowLabel ?? string.Empty).Trim());

            var citedElsewhere = new HashSet<string>(
                draft.ComponentImages.Where(row => !Of(row.BoardLabel)).SelectMany(ComponentRevert.FilesOf)
                    .Concat(draft.ComponentLocalFiles.Where(row => !Of(row.BoardLabel)).Select(row => row.File))
                    .Concat(draft.BoardLocalFiles.Select(row => row.File))
                    .Concat(draft.Schematics.Select(row => row.SchematicImageFile))
                    .Select(BoardFileNames.Normalise),
                StringComparer.OrdinalIgnoreCase);

            return published.ComponentImages.Where(row => Of(row.BoardLabel)).SelectMany(ComponentRevert.FilesOf)
                .Concat(published.ComponentLocalFiles.Where(row => Of(row.BoardLabel)).Select(row => row.File))
                .Select(BoardFileNames.Normalise)
                .Where(name => name.Length > 0 &&
                               !citedElsewhere.Contains(name) &&
                               publishedFiles.TryGetValue(name, out BoardDocument.StoredFileRow? theirs) &&
                               draftFiles.TryGetValue(name, out BoardDocument.StoredFileRow? mine) &&
                               !string.Equals(theirs.Sha256, mine.Sha256, StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Order(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        // The label and every label the draft relabelled into it (ComponentRelabel).
        private static HashSet<string> LabelsOf(BoardData draft, BoardData published, string wanted)
        {
            var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { wanted };

            foreach ((string from, string to) in ComponentRelabel.Between(published.Components, draft.Components))
            {
                if (string.Equals(to, wanted, StringComparison.OrdinalIgnoreCase))
                    labels.Add(from);
            }

            return labels;
        }

        // ###########################################################################################
        // `draft` with the component `label` as the published board has it. The board unchanged
        // (the same object) for a blank label.
        // ###########################################################################################
        public static BoardData ToPublished(BoardData draft, BoardData? published, string? label)
        {
            ArgumentNullException.ThrowIfNull(draft);

            string wanted = label?.Trim() ?? string.Empty;

            if (wanted.Length == 0)
                return draft;

            BoardData before = published ?? new BoardData { HardwareName = string.Empty, BoardName = string.Empty };

            HashSet<string> labels = ComponentRevert.LabelsOf(draft, before, wanted);

            bool Of(string? rowLabel) => labels.Contains((rowLabel ?? string.Empty).Trim());

            // ###########################################################################################
            // *** THE PUBLISHED HIGHLIGHTS UNDER THE DRAFT'S SCHEMATIC NAMES (code review, 2026-10-26). ***
            // A schematic the draft renamed (the same image file under a new name - the rule every draft
            // edit follows, SubmissionRowsBoard.FollowSchematics) keeps its new name: put back under the
            // published one, the highlights named a schematic the draft no longer has - refused at Submit
            // and fixable nowhere in the table. One on an image the draft removed goes with it.
            // ###########################################################################################
            IReadOnlyDictionary<string, string?> renamed = SubmissionRowsBoard.FollowSchematics(before.Schematics, draft.Schematics);
            BoardData publishedHere = renamed.Count == 0
                ? before
                : before.WithComponentHighlights(SchematicRename.FollowHighlights(before.ComponentHighlights, renamed));

            return new BoardData
            {
                RevisionDate = draft.RevisionDate,
                HardwareName = draft.HardwareName,
                BoardName = draft.BoardName,
                Schematics = draft.Schematics,
                Components = ComponentRevert.Restore(draft.Components, before.Components, row => Of(row.BoardLabel)),
                ComponentImages = ComponentRevert.RestoreImages(draft.ComponentImages, before.ComponentImages, row => Of(row.BoardLabel)),
                ComponentHighlights = ComponentRevert.Restore(draft.ComponentHighlights, publishedHere.ComponentHighlights, row => Of(row.BoardLabel)),
                ComponentLocalFiles = ComponentRevert.Restore(draft.ComponentLocalFiles, before.ComponentLocalFiles, row => Of(row.BoardLabel)),
                ComponentLinks = ComponentRevert.Restore(draft.ComponentLinks, before.ComponentLinks, row => Of(row.BoardLabel)),
                ComponentPins = ComponentRevert.Restore(draft.ComponentPins, before.ComponentPins, row => Of(row.BoardLabel)),
                ComponentReplacements = ComponentRevert.Restore(draft.ComponentReplacements, before.ComponentReplacements, row => Of(row.BoardLabel)),
                BoardLocalFiles = draft.BoardLocalFiles,
                BoardLinks = draft.BoardLinks,
                Credits = draft.Credits,
                KiCadImportantSignals = draft.KiCadImportantSignals,
                Regions = draft.Regions,
                RegionColors = draft.RegionColors,
            };
        }

        // ###########################################################################################
        // The images, each kind among its own - as a board file holds them (BoardDocumentMapping), so a
        // component's pictures and baselines, which do not stand together, go back where each was.
        // ###########################################################################################
        private static List<ComponentImageEntry> RestoreImages(
            List<ComponentImageEntry> draftRows,
            List<ComponentImageEntry> publishedRows,
            Func<ComponentImageEntry, bool> ofComponent)
        {
            // Nothing of the component on either side: the draft's very list (Restore says why).
            if (!draftRows.Exists(row => ofComponent(row)) && !publishedRows.Exists(row => ofComponent(row)))
                return draftRows;

            List<ComponentImageEntry> Kind(List<ComponentImageEntry> rows, bool baselines) =>
                rows.Where(row => ComponentImageKinds.IsScopeBaseline(row) == baselines).ToList();

            return
            [
                .. ComponentRevert.Restore(Kind(draftRows, baselines: false), Kind(publishedRows, baselines: false), ofComponent),
                .. ComponentRevert.Restore(Kind(draftRows, baselines: true), Kind(publishedRows, baselines: true), ofComponent),
            ];
        }

        // ###########################################################################################
        // One section: the draft's rows without the component's, each published row of it put back right
        // after the row the published section has before it (by identity, BoardDraftNaturalKeys) - the row
        // of the component before it when they stood together - else first.
        //
        // *** THE FIRST ROW TOO (code review, 2026-11-01). *** It went where the draft's first one was, so a
        // component dragged elsewhere kept that place: "Order of the components changed" stayed, with nothing
        // to take it back. But what the published board does not have - a row the draft added or relabelled -
        // that stood in front of the component stays in front of it: nothing else moves.
        //
        // *** WHERE EACH ROW STANDS IS WORKED OUT ONCE (code review, 2026-11-02). *** It was worked out per
        // row put back, from the keys of the whole section: 98 rows on the C128's U21 were a good 150 ms, on
        // the UI thread, several times per typing pause. Each insert only moves what stands after it.
        // ###########################################################################################
        //
        // *** A SECTION WITH NOTHING OF THE COMPONENT ON EITHER SIDE IS THE DRAFT'S VERY LIST (2026-11-16, performance
        // walkthrough). *** "Is this component changed?" puts it back and compares the boards after every change in the
        // pane; a copy of every section made the differ compare them all, row by row. The same list is no change to it
        // (BoardDataDiffer), and nothing changes a board it was given (BoardData).
        private static List<T> Restore<T>(List<T> draftRows, List<T> publishedRows, Func<T, bool> ofComponent)
            where T : class
        {
            int firstOwn = draftRows.FindIndex(row => ofComponent(row));

            if (firstOwn < 0 && !publishedRows.Exists(row => ofComponent(row)))
                return draftRows;

            int keptInFront = firstOwn < 0 ? 0 : draftRows.Take(firstOwn).Count(row => !ofComponent(row));

            List<T> rows = draftRows.Where(row => !ofComponent(row)).ToList();

            if (!publishedRows.Any(ofComponent))
                return rows;

            string[] publishedKeys = publishedRows.Select(BoardDraftNaturalKeys.ForRow).ToArray();
            var published = new HashSet<string>(publishedKeys, StringComparer.OrdinalIgnoreCase);

            // The last row of each key, as `rows` changes.
            var positions = new Dictionary<string, StrongBox<int>>(rows.Count, StringComparer.OrdinalIgnoreCase);

            for (int index = 0; index < rows.Count; index++)
            {
                ComponentRevert.NotePosition(positions, BoardDraftNaturalKeys.ForRow(rows[index]), index);
            }

            bool first = true;

            for (int publishedIndex = 0; publishedIndex < publishedRows.Count; publishedIndex++)
            {
                if (!ofComponent(publishedRows[publishedIndex]))
                    continue;

                int at = ComponentRevert.AfterTheRowBefore(positions, publishedKeys, publishedIndex);

                while (first && at < keptInFront && !published.Contains(BoardDraftNaturalKeys.ForRow(rows[at])))
                {
                    at++;
                }

                rows.Insert(at, publishedRows[publishedIndex]);

                foreach (StrongBox<int> position in positions.Values)
                {
                    if (position.Value >= at)
                        position.Value++;
                }

                ComponentRevert.NotePosition(positions, publishedKeys[publishedIndex], at);
                first = false;
            }

            return rows;
        }

        private static void NotePosition(Dictionary<string, StrongBox<int>> positions, string key, int index)
        {
            if (positions.TryGetValue(key, out StrongBox<int>? known))
                known.Value = Math.Max(known.Value, index);
            else
                positions[key] = new StrongBox<int>(index);
        }

        // Where a published row goes: after the nearest row before it in the published section that the
        // rows hold - else first.
        private static int AfterTheRowBefore(Dictionary<string, StrongBox<int>> positions, string[] publishedKeys, int publishedIndex)
        {
            for (int index = publishedIndex - 1; index >= 0; index--)
            {
                if (positions.TryGetValue(publishedKeys[index], out StrongBox<int>? position))
                    return position.Value + 1;
            }

            return 0;
        }

        // The files an image row cites: its picture, and a baseline's recording. Never the board's deep capture screens a baseline names
        // too (RecordingScreen): every component's deep captures are in that one file, which no component's undo may put back.
        private static IEnumerable<string> FilesOf(ComponentImageEntry row) => [row.File, row.Recording];
    }
}
