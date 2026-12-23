using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // THE ONE SET OF RULES FOR A BOARD'S ROWS (owner request, 2026-10-02: "integrate the existing
    // validation check into the "Draft" system table view ... either "Error" or "Warning" ... All
    // error should be fixed before submission can be done").
    //
    // There were two checkers until then: the server's SubmissionValidator (errors that refuse a
    // submission, a few warnings) and the app's DataValidator (warnings, written to the log file
    // at launch and nowhere else). Their rules now live HERE, once, and every caller asks this:
    //
    //   - the SERVER (SubmissionValidator), in BoardCheckScope.Submission - exactly the rules,
    //     codes, subjects, messages and order it always had, so what it refuses is unchanged;
    //   - the TABLE (BoardTableDocument, the Drafts tab and the Maintainer tab), in
    //     BoardCheckScope.Everything, marking each problem on its cell;
    //   - the LAUNCH LOG (DataValidator), in Everything too, over every published board.
    //
    // *** AN ERROR IN THE TABLE IS A REFUSAL AT SUBMIT, AND NOTHING ELSE IS. *** Everything adds
    // to Submission only (a) the server's file-name rules, which it applies in another class
    // (SubmissionPathRules.IsSafelyShaped, SubmissionFileRules.TryCheckName - called here, not
    // restated), and (b) WARNINGS. BoardDataChecksTests holds that: every error Everything finds
    // for a defect is one the server's own checks find for it too.
    //
    // *** WHERE A PROBLEM IS, IS AN ENTRY INDEX. *** Index N on a sheet is entry N of that sheet's
    // section - the order BoardWorkbookSchema maps and BuildRows writes - so the table maps it back
    // to the row it built that entry from.
    //
    // Pure: rows and a file lookup in, problems out. The lookup is optional - with none, the
    // existence and spelling of files is simply not checked (the Maintainer tab's table, whose
    // files the server checked when the submission arrived).
    // ###########################################################################################
    public static class BoardDataChecks
    {
        // ###########################################################################################
        // The settings CRT's oscilloscope support knows - what DataValidator logged anything else
        // as a problem against since before submissions existed. Empty is allowed: the columns are
        // optional.
        //
        // *** EVERY SETTING THE PANE OFFERS, AND THE LONGER ONES IT ALWAYS KNEW (code review, 2026-12-07). *** The lists
        // were typed here a second time, from "2nS" and "5mV", while the pane offers ComponentVocabulary's from "1ns" and
        // "1mV" - so a setting picked from CRT's own list was warned of. Now the pane's lists are the one rule, capitals
        // aside, and only what they do not reach is added - the steps of an oscilloscope that has others among it, as a capture
        // writes what the oscilloscope says it is set to: 2.5, 25 and 250 where most have 2, 20 and 200, and 0.5mV a division
        // (code review, 2026-12-23).
        // ###########################################################################################
        private static readonly HashSet<string> AllowedTimeDivValues = new(
            ComponentVocabulary.TimeDivisions
                .Concat(["20S", "50S", "100S", "200S", "500S", "1000S"])
                .Concat(new[] { "ns", "us", "ms", "s" }.SelectMany(unit => new[] { "2.5", "25", "250" }.Select(step => step + unit))),
            StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> AllowedVoltsDivValues = new(
            ComponentVocabulary.VoltDivisions.Concat(["0.5mV", "20V", "50V", "100V"]),
            StringComparer.OrdinalIgnoreCase);

        private static readonly Regex TriggerLevelRegex = new(
            @"^-?\d+(?:\.\d+)?[Vv]$",
            RegexOptions.Compiled | RegexOptions.CultureInvariant);

        public static IReadOnlyList<BoardDataProblem> Check(BoardCheckRows rows, IBoardFileLookup? files, BoardCheckScope scope)
        {
            ArgumentNullException.ThrowIfNull(rows);

            var context = new Context(rows, files, scope);

            // The server's rules, in the server's order (SubmissionValidator.Validate).
            BoardDataChecks.CheckSchematics(context);
            BoardDataChecks.CheckComponents(context);
            BoardDataChecks.CheckComponentImages(context);
            BoardDataChecks.CheckHighlights(context);
            BoardDataChecks.CheckLocalFiles(context);
            BoardDataChecks.CheckLinks(context);

            // Added after the server's own rules (2026-11-01), so theirs keep their order.
            BoardDataChecks.CheckRequiredFields(context);
            BoardDataChecks.CheckPinsOnPackage(context);
            BoardDataChecks.CheckRegions(context);

            // The warnings DataValidator used to log on its own.
            if (scope == BoardCheckScope.Everything)
            {
                BoardDataChecks.CheckOscilloscopeSettings(context);
                BoardDataChecks.CheckOrphanFilesAndLinks(context);
                BoardDataChecks.CheckHighlightCoverage(context);
                BoardDataChecks.CheckPartNumbers(context);
                BoardDataChecks.CheckDuplicateRows(context);
                BoardDataChecks.CheckCrt4Data(context);
                BoardDataChecks.CheckFileAndLinkRegions(context);
            }

            return context.Problems;
        }

        // ###########################################################################################
        // "Board label, Region, Pin and Name" - columns as a sentence names them.
        // ###########################################################################################
        internal static string ListOf(IReadOnlyList<string> names) => names.Count switch
        {
            0 => string.Empty,
            1 => names[0],
            _ => $"{string.Join(", ", names.Take(names.Count - 1))} and {names[^1]}"
        };

        // ###########################################################################################
        // The highest level among problems - None when there are none.
        // ###########################################################################################
        public static BoardProblemLevel Worst(IEnumerable<BoardDataProblem> problems) =>
            problems.Select(problem => problem.Level).DefaultIfEmpty(BoardProblemLevel.None).Max();

        // -------------------------------------------------------------------------------------
        // The server's rules - see SubmissionValidator for the reasoning behind each.
        // -------------------------------------------------------------------------------------

        // ###########################################################################################
        // *** THE FIRST ROW OF A DUPLICATE IS MARKED TOO, IN THE TABLE (owner decision, 2026-10-03:
        // "it should show all rows, and not only last, as the maintainer/contributor then has some
        // context"). *** The server refuses on the LATER rows, as it always has, so Submission's
        // findings are unchanged; Everything adds the same error on the first row of each set, so a
        // duplicate is never one marked row beside a twin that looks fine. Same code, so the table
        // still finds no error the server does not. Applies to schematics and components - the two
        // sheets where a duplicate is the server's error (the other sheets' duplicates are warnings
        // on every row already, CheckDuplicateRows).
        // ###########################################################################################
        private static void CheckSchematics(Context context)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var firstRowOf = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var duplicated = new SortedSet<int>();
            const string sheet = BoardWorkbookSchema.SheetBoardSchematics;

            for (int i = 0; i < context.Rows.Schematics.Count; i++)
            {
                BoardSchematicEntry schematic = context.Rows.Schematics[i];

                if (string.IsNullOrWhiteSpace(schematic.SchematicName))
                {
                    context.Error("schematic.unnamed", string.Empty, "A schematic row has no name.",
                        sheet, i, BoardWorkbookSchema.ColSchematicName);

                    continue;
                }

                // Case-insensitive: two schematics differing only by capitalisation would be
                // indistinguishable to a human, and highlights reference them by name.
                if (!seen.Add(schematic.SchematicName))
                {
                    context.Error(
                        "schematic.duplicate",
                        schematic.SchematicName,
                        $"More than one schematic is named [{schematic.SchematicName}].",
                        sheet, i, BoardWorkbookSchema.ColSchematicName);

                    duplicated.Add(firstRowOf[schematic.SchematicName]);
                }
                else
                {
                    firstRowOf[schematic.SchematicName] = i;
                }

                context.CheckFileReference(
                    schematic.SchematicImageFile,
                    $"schematic [{schematic.SchematicName}]",
                    sheet, i, BoardWorkbookSchema.ColSchematicImageFile);

                BoardDataChecks.CheckOpacity(
                    context, schematic.SchematicHighlightOpacity, sheet, i, BoardWorkbookSchema.ColSchematicHighlightOpacity);
                BoardDataChecks.CheckOpacity(
                    context, schematic.ThumbnailHighlightOpacity, sheet, i, BoardWorkbookSchema.ColThumbnailHighlightOpacity);
                BoardDataChecks.CheckOpacity(
                    context, schematic.TraceHighlightOpacity, sheet, i, BoardWorkbookSchema.ColTraceHighlightOpacity);
                BoardDataChecks.CheckOpacity(
                    context, schematic.OppositeTraceHighlightOpacity, sheet, i, BoardWorkbookSchema.ColOppositeTraceHighlightOpacity);
            }

            if (context.Scope != BoardCheckScope.Everything)
                return;

            foreach (int first in duplicated)
            {
                string name = context.Rows.Schematics[first].SchematicName;

                context.Error(
                    "schematic.duplicate",
                    name,
                    $"More than one schematic is named [{name}] - this is the first of them, the " +
                    "other(s) further down.",
                    sheet, first, BoardWorkbookSchema.ColSchematicName);
            }
        }

        private static void CheckComponents(Context context)
        {
            var seen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var firstRowOf = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var duplicated = new SortedSet<int>();
            const string sheet = BoardWorkbookSchema.SheetComponents;

            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                ComponentEntry component = context.Rows.Components[i];

                if (string.IsNullOrWhiteSpace(component.BoardLabel))
                {
                    context.Error(
                        "component.unlabelled",
                        string.Empty,
                        "A component row has no board label. The label is how everything else " +
                        "refers to it, so a row without one cannot be used.",
                        sheet, i, BoardWorkbookSchema.ColBoardLabel);

                    continue;
                }

                // LABEL + REGION, not the label alone - a regional variant is one row per region
                // (SubmissionValidator's header has the history). A blank region is its own bucket.
                string region = component.Region?.Trim() ?? string.Empty;

                string key = region.Length == 0
                    ? component.BoardLabel.Trim()
                    : component.BoardLabel.Trim() + BoardDraftNaturalKeys.Separator + region;

                if (seen.TryGetValue(key, out string? first))
                {
                    string where = region.Length == 0
                        ? "with no region"
                        : $"in region [{region}]";

                    context.Error(
                        "component.duplicate_label",
                        component.BoardLabel,
                        $"More than one component is labelled [{component.BoardLabel}] {where} " +
                        $"(also [{first}]). Board labels must be unique within a region.",
                        sheet, i, BoardWorkbookSchema.ColBoardLabel);

                    duplicated.Add(firstRowOf[key]);
                }
                else
                {
                    seen[key] = component.BoardLabel.Trim();
                    firstRowOf[key] = i;
                }
            }

            // ###########################################################################################
            // *** NO COMPONENT HAS AN EMPTY CATEGORY (owner decision, 2026-11-01: "No components must
            // have an empty category"). *** A warning of the table's alone until then. An error now, on
            // both sides: it is saved as it stands, marked on its box, and Submit stops on it - every one
            // of the 2,906 published components has a category. Unfinished work stays allowed; it is the
            // submission that needs one.
            // ###########################################################################################
            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                ComponentEntry component = context.Rows.Components[i];

                if (!string.IsNullOrWhiteSpace(component.BoardLabel) && string.IsNullOrWhiteSpace(component.Category))
                {
                    context.Error(
                        "component.no_category",
                        component.BoardLabel.Trim(),
                        $"[{component.BoardLabel.Trim()}] has no category. Give it one - the board's components are sorted by it.",
                        sheet, i, BoardWorkbookSchema.ColCategory);
                }
            }

            if (context.Scope != BoardCheckScope.Everything)
                return;

            foreach (int first in duplicated)
            {
                ComponentEntry component = context.Rows.Components[first];
                string region = component.Region?.Trim() ?? string.Empty;
                string where = region.Length == 0 ? "with no region" : $"in region [{region}]";

                context.Error(
                    "component.duplicate_label",
                    component.BoardLabel,
                    $"More than one component is labelled [{component.BoardLabel.Trim()}] {where} - this " +
                    "is the first of them, the other(s) further down. Board labels must be unique within a region.",
                    sheet, first, BoardWorkbookSchema.ColBoardLabel);
            }
        }

        // ###########################################################################################
        // A component image row with a note and no file IS a note, and valid: the "Pinout" rows that
        // give only a compatible part number (69 of them across the shipped boards). A row with
        // neither declares nothing. The ONE answer to "does this row need a file" - the component
        // editor asks it too (ContributionPackaging.ValidateComponentImageFile), so the editor
        // cannot refuse a row the table and the server accept (owner report, 2026-10-02).
        // ###########################################################################################
        public static bool IsNoteOnlyImage(string? file, string? note) =>
            string.IsNullOrWhiteSpace(file) && !string.IsNullOrWhiteSpace(note);

        private static void CheckComponentImages(Context context)
        {
            var componentLabels = new HashSet<string>(
                context.Rows.Components.Select(component => component.BoardLabel),
                StringComparer.OrdinalIgnoreCase);

            const string sheet = BoardWorkbookSchema.SheetComponentImages;

            for (int i = 0; i < context.Rows.ComponentImages.Count; i++)
            {
                ComponentImageEntry image = context.Rows.ComponentImages[i];

                // A row with a Note and no File is a note, and valid, as is one with a recording, which
                // its image is drawn from; a row with none of them declares nothing and is still reported.
                if (!BoardDataChecks.IsNoteOnlyImage(image.File, image.Note) &&
                    !(string.IsNullOrWhiteSpace(image.File) && !string.IsNullOrWhiteSpace(image.Recording)))
                {
                    context.CheckFileReference(
                        image.File,
                        $"component image for [{image.BoardLabel}]",
                        sheet, i, BoardWorkbookSchema.ColFile);
                }

                // *** A RECORDING IS A RECORDING, NAMED IN ITS OWN COLUMN (2026-12-02; CheckFileReference refuses one anywhere
                // else) *** - the server's rule as the table's.
                if (!string.IsNullOrWhiteSpace(image.Recording))
                {
                    if (OscilloscopeRecording.IsRecording(image.Recording))
                    {
                        context.CheckFileReference(
                            image.Recording,
                            $"oscilloscope recording for [{image.BoardLabel}]",
                            sheet, i, BoardWorkbookSchema.ColRecording, isRecording: true);
                    }
                    else
                    {
                        context.Error(
                            "recording.type",
                            image.Recording.Trim(),
                            $"The oscilloscope recording of [{image.BoardLabel}] is [{image.Recording.Trim()}], which is not a recording - " +
                            $"one is a {OscilloscopeRecording.Extension} file.",
                            sheet, i, BoardWorkbookSchema.ColRecording);
                    }
                }

                // The board's deep capture screens (2026-12-08, RecordingScreen), named the same way - and that file alone.
                if (!string.IsNullOrWhiteSpace(image.RecordingScreen))
                {
                    if (!RecordingScreen.IsScreensFile(image.RecordingScreen))
                    {
                        context.Error(
                            "recording.type",
                            image.RecordingScreen.Trim(),
                            $"The screen of the deep capture of [{image.BoardLabel}] is said to be in [{image.RecordingScreen.Trim()}] - " +
                            $"the board keeps them in [{RecordingScreen.FileName}] alone.",
                            sheet, i, BoardWorkbookSchema.ColRecordingScreen);
                    }
                    else
                    {
                        context.CheckFileReference(
                            image.RecordingScreen,
                            $"screen of the deep capture for [{image.BoardLabel}]",
                            sheet, i, BoardWorkbookSchema.ColRecordingScreen, isScreen: true);
                    }
                }

                if (!string.IsNullOrWhiteSpace(image.BoardLabel) &&
                    !componentLabels.Contains(image.BoardLabel))
                {
                    context.Warning(
                        "image.orphan",
                        image.BoardLabel,
                        $"An image references component [{image.BoardLabel}], which is not in this " +
                        "submission. It will not be shown anywhere.",
                        sheet, i, BoardWorkbookSchema.ColBoardLabel);
                }

                // ###########################################################################################
                // *** A PICTURE CRT CANNOT SHOW (CRT 4.0 step 1, 2026-10-25). *** The component editor
                // refused to save a component with one; it saves it now (unfinished work is fine), and
                // the table says so. A WARNING: the server takes the file, and the popup shows nothing.
                // ###########################################################################################
                if (context.Scope == BoardCheckScope.Everything &&
                    !string.IsNullOrWhiteSpace(image.File) &&
                    !ImageFileTypes.IsDisplayable(image.File))
                {
                    context.Warning(
                        "image.not_displayable",
                        image.File.Trim(),
                        $"The component image [{image.File.Trim()}] for [{image.BoardLabel}] is not a picture CRT can show. " +
                        $"Use one of: {string.Join(", ", ImageFileTypes.DisplayableExtensions)}.",
                        sheet, i, BoardWorkbookSchema.ColFile);
                }
            }
        }

        // ###########################################################################################
        // *** AN OPACITY EVERY MACHINE CAN READ (code review, 2026-10-13). *** CRT reads a highlight
        // opacity with the invariant culture - "0.3", "30%" - so a value written with a decimal
        // COMMA ("0,3", which a CRT on a comma-decimal machine wrote into drafts before
        // WorkbookCellText) reads as nothing and falls back to the default on every machine. A
        // WARNING, as every new rule of the table's is: it never refuses a submission.
        // ###########################################################################################
        private static void CheckOpacity(Context context, string? text, string sheet, int row, string column)
        {
            if (BoardDataChecks.IsReadableOpacity(text))
                return;

            string value = text!.Trim();

            context.Warning(
                "schematic.opacity",
                value,
                $"Opacity [{value}] cannot be read. Write it with a point, like 0.3, or as a percentage, like 30% - " +
                "until then CRT uses its default.",
                sheet, row, column);
        }

        // The opacity rule CRT draws with (RectGeometry.ParseOpacityOrDefault): blank is fine, an
        // optional "%" suffix, otherwise an invariant-culture number.
        internal static bool IsReadableOpacity(string? text)
        {
            string value = (text ?? string.Empty).Trim();

            if (value.Length == 0)
                return true;

            if (value.EndsWith('%'))
                value = value[..^1].Trim();

            return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) &&
                double.IsFinite(parsed);
        }

        // Highlights live in the JSON beside the workbook, in no sheet - so they have no place in
        // the table and are told about apart from it.
        private static void CheckHighlights(Context context)
        {
            var schematicNames = new HashSet<string>(
                context.Rows.Schematics.Select(schematic => schematic.SchematicName),
                StringComparer.OrdinalIgnoreCase);

            foreach (ComponentHighlightEntry highlight in context.Rows.ComponentHighlights)
            {
                string subject = $"{highlight.SchematicName} / {highlight.BoardLabel}";

                if (!schematicNames.Contains(highlight.SchematicName))
                {
                    context.Error(
                        "highlight.unknown_schematic",
                        subject,
                        $"A highlight names schematic [{highlight.SchematicName}], which is not in " +
                        "this submission.",
                        sheet: null, index: -1, column: null);
                }

                if (!BoardDataChecks.TryParseCoordinate(highlight.X, out double x) ||
                    !BoardDataChecks.TryParseCoordinate(highlight.Y, out double y) ||
                    !BoardDataChecks.TryParseCoordinate(highlight.Width, out double width) ||
                    !BoardDataChecks.TryParseCoordinate(highlight.Height, out double height))
                {
                    context.Error(
                        "highlight.unparseable",
                        subject,
                        $"A highlight has coordinates that cannot be read " +
                        $"(x=[{highlight.X}] y=[{highlight.Y}] w=[{highlight.Width}] h=[{highlight.Height}]). " +
                        "Numbers must use a dot as the decimal separator.",
                        sheet: null, index: -1, column: null);

                    continue;
                }

                // Judged as the board file will keep it, in whole pixels (BoardDocumentMapping.AsStored): a width of 0.4 is
                // stored as 0 (code review, 2026-12-07 - Security: published so, every later submission of the board was
                // refused on its own row).
                if (BoardDocumentMapping.AsStored(width) <= 0 || BoardDocumentMapping.AsStored(height) <= 0)
                {
                    context.Error(
                        "highlight.degenerate",
                        subject,
                        $"A highlight has no area (width {width}, height {height}). It would be " +
                        "invisible and could not be adjusted.",
                        sheet: null, index: -1, column: null);
                }

                if (x < 0 || y < 0)
                {
                    context.Error(
                        "highlight.negative_origin",
                        subject,
                        $"A highlight starts outside the image (x {x}, y {y}).",
                        sheet: null, index: -1, column: null);
                }
            }
        }

        private static void CheckLocalFiles(Context context)
        {
            for (int i = 0; i < context.Rows.ComponentLocalFiles.Count; i++)
            {
                ComponentLocalFileEntry file = context.Rows.ComponentLocalFiles[i];

                context.CheckFileReference(
                    file.File, $"file for [{file.BoardLabel}]",
                    BoardWorkbookSchema.SheetComponentLocalFiles, i, BoardWorkbookSchema.ColFile);
            }

            for (int i = 0; i < context.Rows.BoardLocalFiles.Count; i++)
            {
                context.CheckFileReference(
                    context.Rows.BoardLocalFiles[i].File, "board file",
                    BoardWorkbookSchema.SheetBoardLocalFiles, i, BoardWorkbookSchema.ColFile);
            }
        }

        private static void CheckLinks(Context context)
        {
            for (int i = 0; i < context.Rows.ComponentLinks.Count; i++)
            {
                ComponentLinkEntry link = context.Rows.ComponentLinks[i];

                BoardDataChecks.CheckLink(
                    context, link.Url, $"link for [{link.BoardLabel}]",
                    BoardWorkbookSchema.SheetComponentLinks, i);
            }

            // A board link is scoped by Category rather than by a component label.
            for (int i = 0; i < context.Rows.BoardLinks.Count; i++)
            {
                BoardDataChecks.CheckLink(
                    context, context.Rows.BoardLinks[i].Url, "board link",
                    BoardWorkbookSchema.SheetBoardLinks, i);
            }
        }

        // ###########################################################################################
        // *** A ROW OF THE BOARD'S OWN LISTS WITH A FIELD IT NEEDS EMPTY IS AN ERROR, IN BOTH SCOPES
        // (owner request, 2026-11-01: "These errors must be flagged in 'Board status' and then it should
        // not be possible to submit the draft board"). *** BoardRowRequired is the rule: a board file
        // its category and name (an empty file is "file.unreferenced" already, above), a board link its
        // category, name and address, a credit its category and name or handle, an important signal its
        // net and its name - one error on each empty cell, so the table marks the very cell.
        // ###########################################################################################
        private static void CheckRequiredFields(Context context)
        {
            BoardDataChecks.ErrorOnEmpty(
                context, context.Rows.BoardLocalFiles, BoardRowRequired.EmptyColumns, "board file", BoardWorkbookSchema.SheetBoardLocalFiles,
                skip: BoardWorkbookSchema.ColFile);
            BoardDataChecks.ErrorOnEmpty(context, context.Rows.BoardLinks, BoardRowRequired.EmptyColumns, "board link", BoardWorkbookSchema.SheetBoardLinks);
            // Which credits do not stand as published is said of the list - each published credit stands for ONE row
            // (PublishedCredits.Judged; owner report, 2026-11-15).
            IReadOnlySet<CreditEntry> judged = PublishedCredits.Judged(context.Rows.Credits, context.Rows.PublishedCredits);

            BoardDataChecks.ErrorOnEmpty(
                context, context.Rows.Credits ?? [], row => BoardRowRequired.EmptyColumns(row, judged.Contains(row)), "credit", BoardWorkbookSchema.SheetCredits);
            BoardDataChecks.ErrorOnEmpty(
                context, context.Rows.ImportantSignals ?? [], BoardRowRequired.EmptyColumns, "important signal", BoardWorkbookSchema.SheetKiCadImportantSignals);
            BoardDataChecks.CheckBaselinesComplete(context);
            BoardDataChecks.CheckCreditDates(context);
            BoardDataChecks.CheckCreditLengths(context, judged);
        }

        // ###########################################################################################
        // *** A CREDIT'S SHORT FIELDS ARE ONE SHORT LINE (owner request, 2026-11-15: "this should be a one-liner only"). *** "What"
        // and "Which part of it" at most 60 characters, the name or handle 50, the contact 100 (CreditLimits) - on a credit the
        // board has not published as it stands, so what is published stays as it is. An error on the very cell, in both scopes.
        // `judged`: the credits that do not stand as published, worked out once for the checks (code review, 2026-11-16).
        // ###########################################################################################
        private static void CheckCreditLengths(Context context, IReadOnlySet<CreditEntry> judged)
        {
            IReadOnlyList<CreditEntry> credits = context.Rows.Credits ?? [];

            for (int i = 0; i < credits.Count; i++)
            {
                foreach ((string column, int limit, int length) in CreditLimits.TooLong(credits[i], judged.Contains(credits[i])))
                {
                    // The main contribution is the most important updates, not every detail (owner decision, 2026-11-16).
                    string keep = column == BoardWorkbookSchema.ColMainContribution
                        ? "Keep it to the most important updates, not every small detail."
                        : "Keep it to one short line; the main contribution says the rest.";

                    context.Error(
                        "credit.too_long",
                        column,
                        $"This credit's \"{column}\" is {length} characters long - at most {limit}. {keep}",
                        BoardWorkbookSchema.SheetCredits, i, column);
                }
            }
        }

        // ###########################################################################################
        // *** A CREDIT'S DATE IS EMPTY OR A DATE (2026-11-14). *** It is when the credit was published, set by the server
        // (PublishMerge) and changed only by a maintainer in the table - and the credits are kept in its order
        // (CreditOrder), which a date that cannot be read would put out of place for good. Read by the board's own rule
        // (DraftRevisionComparer), "2026-November-14" its shape.
        // ###########################################################################################
        private static void CheckCreditDates(Context context)
        {
            IReadOnlyList<CreditEntry> credits = context.Rows.Credits ?? [];

            for (int i = 0; i < credits.Count; i++)
            {
                if (CreditOrder.IsUnreadable(credits[i].Date))
                {
                    context.Error(
                        "credit.date_unreadable",
                        credits[i].Date.Trim(),
                        $"This credit's date [{credits[i].Date.Trim()}] cannot be read as a date - write it as 2026-November-14, or leave it empty for the day it is published.",
                        BoardWorkbookSchema.SheetCredits, i, BoardWorkbookSchema.ColDate);
                }
            }
        }

        // ###########################################################################################
        // *** AN OSCILLOSCOPE BASELINE'S SIGNAL NAME AND IMAGE ARE MANDATORY (owner request, 2026-11-02:
        // "the Pin + Signal name + image are mandatory") - the settings are not. *** No shipped row lacks
        // either (measured that day). A code of its own: Board status says it among the components' errors,
        // never as one of the board's own lists' rows. An image a row without a note lacks is its
        // "file.unreferenced" already (CheckComponentImages), so a row with a note alone is the one said here.
        // ###########################################################################################
        private static void CheckBaselinesComplete(Context context)
        {
            for (int i = 0; i < context.Rows.ComponentImages.Count; i++)
            {
                ComponentImageEntry row = context.Rows.ComponentImages[i];

                foreach (string column in BoardRowRequired.EmptyColumns(row))
                {
                    if (column == BoardWorkbookSchema.ColFile && !BoardDataChecks.IsNoteOnlyImage(row.File, row.Note))
                    {
                        continue;
                    }

                    string label = (row.BoardLabel ?? string.Empty).Trim();

                    context.Error(
                        "baseline.required_empty",
                        label,
                        $"This oscilloscope baseline of [{label}], pin {(row.Pin ?? string.Empty).Trim()}, has no {BoardRowRequired.BaselineFieldName(column)}.",
                        BoardWorkbookSchema.SheetComponentImages, i, column);
                }
            }
        }

        // ###########################################################################################
        // *** A PIN MUST BE ON THE COMPONENT'S CASE (owner request, 2026-11-01: "if I e.g. put pin 48 on a
        // 24 pin package, this is an error"). *** An oscilloscope baseline's pin and a pinout's - each against
        // the package of the component's row in its region. A case whose count CRT cannot tell, a
        // component with none picked and a pin named rather than numbered say nothing
        // (ComponentVocabulary.IsOnPackage): no published board names a package yet, so nothing
        // published can fall foul of it.
        // ###########################################################################################
        private static void CheckPinsOnPackage(Context context)
        {
            // ###########################################################################################
            // Each component's cases worked out ONCE, and only those that decide (code review, 2026-11-01: a board with
            // thousands of pin rows scanned every component row for each, at every settled edit of the table; and code
            // review, 2026-12-07, Security: still every row of the pin's component for each pin, and with every case
            // refusing nothing stopped early - an anonymous submission of 100,000 rows of "U1" and 100,000 pins kept the
            // server busy for hours). ComponentCases keeps PackageRefusing's very answer.
            // ###########################################################################################
            var byLabel = new Dictionary<string, ComponentCases>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                ComponentEntry row = context.Rows.Components[i];
                string label = (row.BoardLabel ?? string.Empty).Trim();

                if (!byLabel.TryGetValue(label, out ComponentCases? cases))
                {
                    byLabel[label] = cases = new ComponentCases();
                }

                cases.Add(row, i);
            }

            for (int i = 0; i < context.Rows.ComponentImages.Count; i++)
            {
                ComponentImageEntry row = context.Rows.ComponentImages[i];

                if (ComponentImageKinds.IsScopeBaseline(row))
                {
                    BoardDataChecks.ErrorOutsidePackage(context, byLabel, row.BoardLabel, row.Region, row.Pin, "oscilloscope baseline", BoardWorkbookSchema.SheetComponentImages, i);
                }
            }

            IReadOnlyList<ComponentPinEntry> pins = context.Rows.ComponentPins ?? [];

            for (int i = 0; i < pins.Count; i++)
            {
                BoardDataChecks.ErrorOutsidePackage(context, byLabel, pins[i].BoardLabel, pins[i].Region, pins[i].Pin, "pin", BoardWorkbookSchema.SheetComponentPins, i);
            }
        }

        private static void ErrorOutsidePackage(Context context, Dictionary<string, ComponentCases> byLabel, string? label, string? region, string? pin, string what, string sheet, int index)
        {
            string wanted = (label ?? string.Empty).Trim();

            if (wanted.Length > 0 && byLabel.TryGetValue(wanted, out ComponentCases? cases) && cases.Refusing(region, pin) is { } package)
            {
                context.Error(
                    "pin.outside_package",
                    (label ?? string.Empty).Trim(),
                    $"This {what} of [{(label ?? string.Empty).Trim()}] says pin {(pin ?? string.Empty).Trim()}. {BoardDataChecks.PinNotOnPackage(pin, package)}",
                    sheet, index, BoardWorkbookSchema.ColPin);
            }
        }

        // ###########################################################################################
        // The case that has no such pin - null when it can be on the component. A row with no region is
        // on every region's case, so every one of them has to refuse it: the same rule the error above
        // and the mark on the pin's box in the component pane go by.
        // ###########################################################################################
        public static string? PackageRefusing(IEnumerable<ComponentEntry> components, string? label, string? region, string? pin)
        {
            ArgumentNullException.ThrowIfNull(components);

            // A pin named and not numbered is on any case - nothing to look up.
            if (ComponentVocabulary.PinNumberOf(pin) is null)
            {
                return null;
            }

            string wanted = (label ?? string.Empty).Trim();

            if (wanted.Length == 0)
            {
                return null;
            }

            var cases = new ComponentCases();
            int index = 0;

            foreach (ComponentEntry row in components)
            {
                if (string.Equals((row.BoardLabel ?? string.Empty).Trim(), wanted, StringComparison.OrdinalIgnoreCase))
                {
                    cases.Add(row, index);
                }

                index++;
            }

            return cases.Refusing(region, pin);
        }

        // ###########################################################################################
        // *** ONE COMPONENT'S CASES, KEPT AS THE FEW THAT DECIDE (code review, 2026-12-07, Security). *** A pin is refused
        // when EVERY case it stands on refuses it (ComponentVocabulary.IsOnPackage) - the rows of its region and those of no
        // region, or every row for a pin of no region - and the first such row's case is the one named. Of those rows only
        // a few can decide: a case CRT cannot count (it takes every pin), the case of most pins (a pin past it is past
        // every narrower one), and one oscillator's can of each kind (the same corners). So each part - every row, the rows
        // of no region, each region's - keeps just those, and a pin is judged against at most eight cases however many rows
        // the component has: PackageRefusing's very answer, in time proportional to the board.
        // ###########################################################################################
        private sealed class ComponentCases
        {
            private readonly DecidingCases thisEvery = new();

            private readonly DecidingCases thisRegionless = new();

            private readonly Dictionary<string, DecidingCases> thisByRegion = new(StringComparer.OrdinalIgnoreCase);

            // A row of the component, `index` its place on the board - the first row of a pin's cases is the one named.
            public void Add(ComponentEntry row, int index)
            {
                string region = (row.Region ?? string.Empty).Trim();

                this.thisEvery.Add(row, index);

                if (region.Length == 0)
                {
                    this.thisRegionless.Add(row, index);
                }
                else
                {
                    if (!this.thisByRegion.TryGetValue(region, out DecidingCases? own))
                    {
                        this.thisByRegion[region] = own = new DecidingCases();
                    }

                    own.Add(row, index);
                }
            }

            // The case that has no such pin - null when it can be on the component (ComponentPaneEdits.InRegion's rule).
            public string? Refusing(string? region, string? pin)
            {
                if (ComponentVocabulary.PinNumberOf(pin) is null)
                {
                    return null;
                }

                string rowRegion = (region ?? string.Empty).Trim();
                DecidingCases[] parts = rowRegion.Length == 0
                    ? [this.thisEvery]
                    : this.thisByRegion.TryGetValue(rowRegion, out DecidingCases? own) ? [this.thisRegionless, own] : [this.thisRegionless];

                ComponentEntry? first = parts.Where(part => part.First is not null).MinBy(part => part.FirstIndex)?.First;

                return first is not null && parts.SelectMany(part => part.Deciding).All(row => !ComponentVocabulary.IsOnPackage(row.Package, pin))
                    ? first.Package?.Trim()
                    : null;
            }
        }

        // Of some rows of a component: the first, and the cases that decide whether a pin is on every one of them.
        private sealed class DecidingCases
        {
            private ComponentEntry? thisTakesEveryPin;

            private ComponentEntry? thisWidest;

            private int thisWidestCount;

            private readonly Dictionary<int, ComponentEntry> thisCans = [];

            public ComponentEntry? First { get; private set; }

            public int FirstIndex { get; private set; }

            public IEnumerable<ComponentEntry> Deciding =>
                new[] { this.thisTakesEveryPin, this.thisWidest }.OfType<ComponentEntry>().Concat(this.thisCans.Values);

            public void Add(ComponentEntry row, int index)
            {
                if (this.First is null)
                {
                    this.First = row;
                    this.FirstIndex = index;
                }

                // IsOnPackage's own order: an oscillator's can, then a case of a count, else one it cannot count.
                if (ComponentVocabulary.OscillatorOf(row.Package) is { } can)
                {
                    this.thisCans.TryAdd(can.Positions, row);
                }
                else if (ComponentVocabulary.PinCountOf(row.Package) is int count)
                {
                    if (this.thisWidest is null || count > this.thisWidestCount)
                    {
                        this.thisWidest = row;
                        this.thisWidestCount = count;
                    }
                }
                else
                {
                    this.thisTakesEveryPin ??= row;
                }
            }
        }

        // ###########################################################################################
        // *** Security (code review, 2026-11-01): WHAT A BOARD SAYS ABOUT ITS REGIONS IS NAMES BoardRegions.NameProblem
        // TAKES. *** A submission's "regions" reaches the publish as sent: a JSON null made every Approve of it throw once
        // the stored files were written. PAL and NTSC alone until 2026-11-09 (owner request: "so we are prepared for other
        // regions") - any name of the rule since, each once, at most BoardRegions.MostRegions.
        // ###########################################################################################
        private static void CheckRegions(Context context)
        {
            var taken = new List<string>();

            foreach (string? region in context.Rows.Regions ?? [])
            {
                if (BoardRegions.NameProblem(region, taken) is { } problem)
                {
                    context.Error(
                        "regions.unknown",
                        region ?? string.Empty,
                        $"The board says it comes in [{region}], which cannot be a region: {problem}",
                        null, -1, null);
                }
                else
                {
                    taken.Add(region!.Trim());
                }
            }

            // A board with regions comes in two at least (BoardRegions.FewestRegions - code review, 2026-11-09: one region
            // passed and was published, a board CRT's own "Board: Regions" never makes - one button, nothing to switch to).
            // Said of a list of that one alone: a second name refused above is said there.
            if (taken.Count is > 0 and < BoardRegions.FewestRegions && (context.Rows.Regions?.Count ?? 0) == taken.Count)
            {
                context.Error(
                    "regions.unknown",
                    taken[0],
                    $"The board says it comes in [{taken[0]}] alone: a board told apart by region comes in {BoardRegions.FewestRegions} at least - or none.",
                    null, -1, null);
            }

            // *** Security (owner request, 2026-11-11): A REGION'S COLORS ARE "#RRGGBB", OF A REGION THE BOARD SAYS, EACH ONCE
            // (RegionColors.Problems). *** They are drawn on every CRT once published, so nothing else may reach one. Regions not
            // sent keep the published ones, which colors sent beside them are not held to.
            IReadOnlyList<string?> said = context.Rows.Regions is { } regions
                ? [.. regions]
                : [.. (context.Rows.RegionColors ?? []).Select(row => row?.Region)];

            foreach ((string region, string problem) in RegionColors.Problems(context.Rows.RegionColors, said))
            {
                context.Error("regions.color", region, problem, null, -1, null);
            }

            // Security (code review, 2026-11-11): with no regions sent, the color rows name their regions themselves - so
            // each name is held to the rule every region's name is (BoardRegions.NameProblem), and to its number. Else any
            // text, at any length and count, reached the published board file. A name twice is Problems' to say.
            if (context.Rows.Regions is null)
            {
                var named = new List<string>();

                foreach (RegionColorEntry? row in context.Rows.RegionColors ?? [])
                {
                    string region = row?.Region?.Trim() ?? string.Empty;

                    if (named.Contains(region, StringComparer.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (BoardRegions.NameProblem(region, named) is { } problem)
                    {
                        context.Error("regions.color", region, problem, null, -1, null);
                        continue;
                    }

                    named.Add(region);
                }
            }
        }

        // What is wrong with such a pin, for the box it is marked on too.
        public static string PinNotOnPackage(string? pin, string? package)
        {
            // An oscillator's can has a pin at each corner of its DIP's places alone (ComponentVocabulary.OscillatorOf).
            (string article, string pins) = ComponentVocabulary.OscillatorOf(package) is { } can
                ? ("An", $"only pins {string.Join(", ", can.Pins.SkipLast(1))} and {can.Pins[^1]}")
                : ("A", $"{ComponentVocabulary.PinCountOf(package)} pins");

            return $"{article} {(package ?? string.Empty).Trim()} has {pins}, so there is no pin {(pin ?? string.Empty).Trim()} - correct the pin, or the package under \"Pinout\".";
        }

        private static void ErrorOnEmpty<T>(
            Context context,
            IReadOnlyList<T> rows,
            Func<T, IReadOnlyList<string>> emptyColumns,
            string what,
            string sheet,
            string? skip = null)
        {
            for (int i = 0; i < rows.Count; i++)
            {
                foreach (string column in emptyColumns(rows[i]).Where(column => column != skip))
                {
                    context.Error(
                        "row.required_empty",
                        column,
                        $"This {what} has no \"{column}\". Fill it in - the board cannot be submitted while it is empty.",
                        sheet, i, column);
                }
            }
        }

        // ###########################################################################################
        // A link must be a whole http or https address - see SubmissionValidator. The ONE rule: the
        // error below, and the mark on the address's box in the component pane (code review, 2026-11-01:
        // "www.lemon64.com" opened from its "Open link", LinkTarget adding the https://, with nothing on
        // the row - and Submit refused it). An empty link is no refused one: BoardRowRequired says
        // whether it needs to be there.
        // ###########################################################################################
        public static bool IsRefusedLink(string? link) =>
            !string.IsNullOrWhiteSpace(link) &&
            !(Uri.TryCreate(link, UriKind.Absolute, out Uri? uri)
              && (string.Equals(uri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                  || string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)));

        private static void CheckLink(Context context, string? link, string description, string sheet, int index)
        {
            if (BoardDataChecks.IsRefusedLink(link))
            {
                context.Error(
                    "link.not_web",
                    link!,
                    $"A {description} is [{link}], which is not an http:// or https:// address. " +
                    "Write the whole address, such as https://www.example.com.",
                    sheet, index, BoardWorkbookSchema.ColUrl);
            }
        }

        // -------------------------------------------------------------------------------------
        // The local warnings - what DataValidator logged at launch, now shown where the row is.
        // -------------------------------------------------------------------------------------

        private static void CheckOscilloscopeSettings(Context context)
        {
            const string sheet = BoardWorkbookSchema.SheetComponentImages;

            for (int i = 0; i < context.Rows.ComponentImages.Count; i++)
            {
                ComponentImageEntry image = context.Rows.ComponentImages[i];

                string timeDiv = (image.TimeDiv ?? string.Empty).Trim();
                if (timeDiv.Length > 0 && !BoardDataChecks.AllowedTimeDivValues.Contains(timeDiv))
                {
                    context.Warning(
                        "image.time_div",
                        timeDiv,
                        $"T/DIV [{timeDiv}] is not a setting CRT knows. It is written like 500nS, 20uS, 1mS or 2S.",
                        sheet, i, BoardWorkbookSchema.ColTimeDiv);
                }

                string voltsDiv = (image.VoltsDiv ?? string.Empty).Trim();
                if (voltsDiv.Length > 0 && !BoardDataChecks.AllowedVoltsDivValues.Contains(voltsDiv))
                {
                    context.Warning(
                        "image.volts_div",
                        voltsDiv,
                        $"V/DIV [{voltsDiv}] is not a setting CRT knows. It is written like 50mV, 500mV, 1V or 5V.",
                        sheet, i, BoardWorkbookSchema.ColVoltsDiv);
                }

                string triggerLevel = (image.TriggerLevelVolts ?? string.Empty).Trim();
                if (triggerLevel.Length > 0 && !BoardDataChecks.TriggerLevelRegex.IsMatch(triggerLevel))
                {
                    context.Warning(
                        "image.trigger_level",
                        triggerLevel,
                        $"T.LVL [{triggerLevel}] is not a voltage CRT can read. It is written like 1.4V or -2V.",
                        sheet, i, BoardWorkbookSchema.ColTriggerLevelVolts);
                }
            }
        }

        // The image sheet's orphans are the server's own warning (image.orphan, above); files and
        // links naming a component that does not exist were only ever in the log.
        private static void CheckOrphanFilesAndLinks(Context context)
        {
            HashSet<string> labels = context.ComponentLabels;

            for (int i = 0; i < context.Rows.ComponentLocalFiles.Count; i++)
            {
                string label = (context.Rows.ComponentLocalFiles[i].BoardLabel ?? string.Empty).Trim();

                if (label.Length > 0 && !labels.Contains(label))
                {
                    context.Warning(
                        "file.orphan",
                        label,
                        $"This file is for component [{label}], which is not in the Components sheet. It will not be shown anywhere.",
                        BoardWorkbookSchema.SheetComponentLocalFiles, i, BoardWorkbookSchema.ColBoardLabel);
                }
            }

            for (int i = 0; i < context.Rows.ComponentLinks.Count; i++)
            {
                string label = (context.Rows.ComponentLinks[i].BoardLabel ?? string.Empty).Trim();

                if (label.Length > 0 && !labels.Contains(label))
                {
                    context.Warning(
                        "link.orphan",
                        label,
                        $"This link is for component [{label}], which is not in the Components sheet. It will not be shown anywhere.",
                        BoardWorkbookSchema.SheetComponentLinks, i, BoardWorkbookSchema.ColBoardLabel);
                }
            }
        }

        // ###########################################################################################
        // Components and highlights that do not meet: a component nothing marks on any schematic,
        // and a highlight for a component that is not there. Highlights are drawn in the label
        // editor, not typed into a sheet, so a component's own row is where its missing highlight
        // is told; a stray highlight has no row at all.
        //
        // *** TOLD ONCE PER COMPONENT, ON ITS FIRST ROW (owner decision, 2026-11-04: "it should only be
        // reported once as it is ONE physical component only"): *** one different per region is a row per
        // region, and a mark belongs to the label, so marking it once clears them all.
        // ###########################################################################################
        private static void CheckHighlightCoverage(Context context)
        {
            var highlighted = new HashSet<string>(
                context.Rows.ComponentHighlights
                    .Select(highlight => (highlight.BoardLabel ?? string.Empty).Trim())
                    .Where(label => label.Length > 0),
                StringComparer.OrdinalIgnoreCase);

            var told = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                string label = (context.Rows.Components[i].BoardLabel ?? string.Empty).Trim();

                if (label.Length > 0 && !highlighted.Contains(label) && told.Add(label))
                {
                    context.Warning(
                        "component.no_highlight",
                        label,
                        $"Component [{label}] is not marked on any schematic, so CRT cannot point it out on the board. " +
                        "Mark it with \"Mark components manually\" under \"Board: Schematic images\" on the \"Contribute\" tab.",
                        BoardWorkbookSchema.SheetComponents, i, BoardWorkbookSchema.ColBoardLabel);
                }
            }

            HashSet<string> labels = context.ComponentLabels;

            foreach (ComponentHighlightEntry highlight in context.Rows.ComponentHighlights)
            {
                string label = (highlight.BoardLabel ?? string.Empty).Trim();

                if (label.Length > 0 && !labels.Contains(label))
                {
                    context.Warning(
                        "highlight.orphan",
                        $"{highlight.SchematicName} / {label}",
                        $"Schematic [{highlight.SchematicName}] marks component [{label}], which is not in the Components sheet.",
                        sheet: null, index: -1, column: null);
                }
            }
        }

        // ###########################################################################################
        // One part number, two different chips: a part number names ONE chip, so the same one on
        // components with different technical names is almost certainly a copy-and-paste slip (the
        // C64 250407's PLA once carried the 4066's). Every row involved is marked, naming the others.
        // ###########################################################################################
        private static void CheckPartNumbers(Context context)
        {
            var byPartNumber = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                ComponentEntry component = context.Rows.Components[i];
                string partNumber = (component.PartNumber ?? string.Empty).Trim();
                string technicalName = (component.TechnicalNameOrValue ?? string.Empty).Trim();

                if (partNumber.Length == 0 || technicalName.Length == 0)
                    continue;

                if (!byPartNumber.TryGetValue(partNumber, out List<int>? indexes))
                {
                    indexes = [];
                    byPartNumber[partNumber] = indexes;
                }

                indexes.Add(i);
            }

            foreach ((string partNumber, List<int> indexes) in byPartNumber)
            {
                List<string> names = indexes
                    .Select(i => context.Rows.Components[i].TechnicalNameOrValue.Trim())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                if (names.Count < 2)
                    continue;

                foreach (int i in indexes)
                {
                    ComponentEntry component = context.Rows.Components[i];
                    string own = component.TechnicalNameOrValue.Trim();

                    IEnumerable<string> others = indexes
                        .Where(other => other != i)
                        .Select(other => context.Rows.Components[other])
                        .Where(other => !string.Equals(other.TechnicalNameOrValue.Trim(), own, StringComparison.OrdinalIgnoreCase))
                        .Select(other => $"{other.BoardLabel.Trim()} ({other.TechnicalNameOrValue.Trim()})");

                    context.Warning(
                        "component.part_number_mixed",
                        partNumber,
                        $"Part-number [{partNumber}] is also used for {string.Join(", ", others)}. " +
                        "One part-number names one kind of chip - check it was not copied from another row.",
                        BoardWorkbookSchema.SheetComponents, i, BoardWorkbookSchema.ColPartNumber);
                }
            }
        }

        // ###########################################################################################
        // *** ROWS WITH THE SAME IDENTITY (owner request, 2026-10-03: "Should flagged now be treated
        // as warnings?"; cases agreed with the project owner). *** Two rows on a sheet with the
        // same natural key are both saved and published, but BoardDataDiffer pairs only the FIRST
        // with the published data - so a change in the others is counted nowhere and a maintainer
        // is shown nothing of it. The table drew such rows violet ("Flagged") until then; it is a
        // warning now, on EVERY row of the set, on the first identity column. The identity is
        // BoardDraftNaturalKeys' - the differ's own.
        //
        // Components and Board schematics are not here: a duplicate there is the server's ERROR
        // (component.duplicate_label, schematic.duplicate, above), and a row is not told twice.
        // ###########################################################################################
        private static void CheckDuplicateRows(Context context)
        {
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetComponentImages, context.Rows.ComponentImages);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetComponentLocalFiles, context.Rows.ComponentLocalFiles);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetComponentLinks, context.Rows.ComponentLinks);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetBoardLocalFiles, context.Rows.BoardLocalFiles);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetBoardLinks, context.Rows.BoardLinks);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetCredits, context.Rows.Credits ?? []);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetKiCadImportantSignals, context.Rows.ImportantSignals ?? []);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetComponentPins, context.Rows.ComponentPins ?? []);
            BoardDataChecks.WarnDuplicates(context, BoardWorkbookSchema.SheetComponentReplacements, context.Rows.ComponentReplacements ?? []);
        }

        // ###########################################################################################
        // *** CRT 4.0's OWN DATA (step 2, 2026-10-25) - every rule a WARNING. *** The server knows
        // none of these: a new local rule is a warning, and unfinished work is fine - so an empty
        // value is never a problem, only one CRT will not understand, or a row that belongs nowhere.
        //
        //   - a short description longer than its limit (ComponentVocabulary.ShortDescriptionLimit;
        //     14 of the 539 published ones, 2026-11-03);
        //   - a pin or replacement row for a component the board does not have, as files and links;
        //   - a pin with no number, a replacement with no part number - nothing to show it by;
        //   - a pin's direction and a replacement's kind outside their words (ComponentVocabulary).
        // ###########################################################################################
        private static void CheckCrt4Data(Context context)
        {
            HashSet<string> labels = context.ComponentLabels;

            for (int i = 0; i < context.Rows.Components.Count; i++)
            {
                ComponentEntry component = context.Rows.Components[i];
                string description = (component.Description ?? string.Empty).Trim();

                if (description.Length > ComponentVocabulary.ShortDescriptionLimit)
                {
                    context.Warning(
                        "component.long_description",
                        (component.BoardLabel ?? string.Empty).Trim(),
                        $"\"{BoardWorkbookSchema.DescriptionHeading}\" of [{(component.BoardLabel ?? string.Empty).Trim()}] is {description.Length} characters; the popup has room for " +
                        $"{ComponentVocabulary.ShortDescriptionLimit}. Shorten it.",
                        BoardWorkbookSchema.SheetComponents, i, BoardWorkbookSchema.ColDescription);
                }
            }

            IReadOnlyList<ComponentPinEntry> pins = context.Rows.ComponentPins ?? [];
            const string pinSheet = BoardWorkbookSchema.SheetComponentPins;

            for (int i = 0; i < pins.Count; i++)
            {
                ComponentPinEntry pin = pins[i];
                string label = (pin.BoardLabel ?? string.Empty).Trim();
                string direction = (pin.Direction ?? string.Empty).Trim();

                if (label.Length > 0 && !labels.Contains(label))
                {
                    context.Warning(
                        "pin.orphan",
                        label,
                        $"This pin is for component [{label}], which is not in the Components sheet. It will not be shown anywhere.",
                        pinSheet, i, BoardWorkbookSchema.ColBoardLabel);
                }

                if (string.IsNullOrWhiteSpace(pin.Pin))
                {
                    context.Warning(
                        "pin.unnumbered",
                        label,
                        $"A pin of [{label}] has no pin number, so it cannot be drawn on the pinout. Give it the number on the case.",
                        pinSheet, i, BoardWorkbookSchema.ColPin);
                }

                if (!ComponentVocabulary.IsKnownOrEmpty(ComponentVocabulary.PinDirections, direction))
                {
                    context.Warning(
                        "pin.direction",
                        direction,
                        $"Direction [{direction}] is not one CRT knows. Use one of: {string.Join(", ", ComponentVocabulary.PinDirections)}.",
                        pinSheet, i, BoardWorkbookSchema.ColDirection);
                }
            }

            IReadOnlyList<ComponentReplacementEntry> replacements = context.Rows.ComponentReplacements ?? [];
            const string replacementSheet = BoardWorkbookSchema.SheetComponentReplacements;

            for (int i = 0; i < replacements.Count; i++)
            {
                ComponentReplacementEntry replacement = replacements[i];
                string label = (replacement.BoardLabel ?? string.Empty).Trim();
                string kind = (replacement.Kind ?? string.Empty).Trim();

                if (label.Length > 0 && !labels.Contains(label))
                {
                    context.Warning(
                        "replacement.orphan",
                        label,
                        $"This replacement part is for component [{label}], which is not in the Components sheet. It will not be shown anywhere.",
                        replacementSheet, i, BoardWorkbookSchema.ColBoardLabel);
                }

                if (string.IsNullOrWhiteSpace(replacement.PartNumber))
                {
                    context.Warning(
                        "replacement.no_part_number",
                        label,
                        $"A replacement part for [{label}] has no part number, so nobody can tell which part it is.",
                        replacementSheet, i, BoardWorkbookSchema.ColPartNumber);
                }

                if (!ComponentVocabulary.IsKnownOrEmpty(ComponentVocabulary.ReplacementKinds, kind))
                {
                    context.Warning(
                        "replacement.kind",
                        kind,
                        $"Kind [{kind}] is not one CRT knows. Use one of: {string.Join(", ", ComponentVocabulary.ReplacementKinds)}.",
                        replacementSheet, i, BoardWorkbookSchema.ColKind);
                }
            }
        }

        // ###########################################################################################
        // A FILE OR A LINK OF A REGION THAT DOES NOT EXIST (code review, 2026-11-02). Its Region says PAL,
        // NTSC or nothing (owner request, 2026-11-02); any other word typed in the table shows the row in
        // NEITHER region, so it is gone from the pane, the popup and the "Resources" tab with nothing said.
        // Warned on its cell, as every new local rule is - the server takes it.
        // ###########################################################################################
        private static void CheckFileAndLinkRegions(Context context)
        {
            // The board's regions as these rows say them - its own list, or PAL and NTSC where it names none.
            List<string> regions = BoardRegions.Cleaned(context.Rows.Regions);
            IReadOnlyList<string> known = regions.Count > 0 ? regions : BoardRegions.PalAndNtsc;

            void Check(string? region, string sheet, int index)
            {
                string word = (region ?? string.Empty).Trim();

                if (word.Length > 0 && !known.Contains(word, StringComparer.OrdinalIgnoreCase))
                {
                    context.Warning(
                        "row.region",
                        word,
                        $"Region [{word}] is not one the board comes in, so this row shows in none. Write {BoardRegions.Joined(known, "or")}, or leave it empty for every region.",
                        sheet, index, BoardWorkbookSchema.ColRegion);
                }
            }

            for (int i = 0; i < context.Rows.ComponentLocalFiles.Count; i++)
            {
                Check(context.Rows.ComponentLocalFiles[i].Region, BoardWorkbookSchema.SheetComponentLocalFiles, i);
            }

            for (int i = 0; i < context.Rows.ComponentLinks.Count; i++)
            {
                Check(context.Rows.ComponentLinks[i].Region, BoardWorkbookSchema.SheetComponentLinks, i);
            }

            for (int i = 0; i < context.Rows.BoardLocalFiles.Count; i++)
            {
                Check(context.Rows.BoardLocalFiles[i].Region, BoardWorkbookSchema.SheetBoardLocalFiles, i);
            }

            for (int i = 0; i < context.Rows.BoardLinks.Count; i++)
            {
                Check(context.Rows.BoardLinks[i].Region, BoardWorkbookSchema.SheetBoardLinks, i);
            }
        }

        private static void WarnDuplicates<T>(Context context, string sheet, IReadOnlyList<T> entries)
            where T : notnull
        {
            var keys = entries.Select(entry => BoardDraftNaturalKeys.ForRow(entry)).ToList();

            Dictionary<string, int> countByKey = keys
                .GroupBy(key => key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Count(), StringComparer.OrdinalIgnoreCase);

            IReadOnlyList<string> columns = BoardDraftNaturalKeys.ColumnsOf(sheet);
            string identity = BoardDataChecks.ListOf(columns);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < entries.Count; i++)
            {
                int count = countByKey[keys[i]];
                if (count < 2)
                    continue;

                string message = seen.Add(keys[i])
                    ? $"Another row on this sheet has the same {identity}. Only this one, the first, is compared with the " +
                      $"published data, so a change in the {(count == 2 ? "other" : "others")} is not shown to a maintainer. " +
                      "Make them differ, or delete one."
                    : $"Another row on this sheet has the same {identity}. Only the first is compared with the published " +
                      "data, so a change in this one is not shown to a maintainer. Make them differ, or delete one.";

                context.Warning("row.duplicate", BoardDraftNaturalKeys.Describe(keys[i]), message, sheet, i, columns[0]);
            }
        }

        // ###########################################################################################
        // INVARIANT CULTURE ONLY - see SubmissionValidator: "1,5" is a malformed value, not 1.5.
        //
        // *** AND ONLY WHAT A BOARD FILE CAN HOLD (code review, 2026-11-02). *** "NaN", "Infinity" and
        // "1E12" parse, and pass the area and origin checks below (NaN compares false with everything),
        // but the writer refuses them - so a hand-made submission reached the queue and every Approve
        // of it failed. BoardDocumentMapping.FitsWholeNumber is the writer's own rule.
        // ###########################################################################################
        private static bool TryParseCoordinate(string? value, out double result)
        {
            result = 0;

            if (string.IsNullOrWhiteSpace(value))
                return false;

            return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result) &&
                   BoardDocumentMapping.FitsWholeNumber(result);
        }

        // ###########################################################################################
        // One run's state: the rows, the lookup, and the problems found so far.
        // ###########################################################################################
        private sealed class Context(BoardCheckRows rows, IBoardFileLookup? files, BoardCheckScope scope)
        {
            private HashSet<string>? thisComponentLabels;

            public BoardCheckRows Rows { get; } = rows;

            public BoardCheckScope Scope { get; } = scope;

            public List<BoardDataProblem> Problems { get; } = [];

            // The Components sheet's labels, trimmed and ignoring case - the local rules' view.
            public HashSet<string> ComponentLabels => this.thisComponentLabels ??= new HashSet<string>(
                this.Rows.Components
                    .Select(component => (component.BoardLabel ?? string.Empty).Trim())
                    .Where(label => label.Length > 0),
                StringComparer.OrdinalIgnoreCase);

            public void Error(string code, string subject, string message, string? sheet, int index, string? column) =>
                this.Problems.Add(new BoardDataProblem(BoardProblemLevel.Error, code, subject, message, sheet, index, column));

            public void Warning(string code, string subject, string message, string? sheet, int index, string? column) =>
                this.Problems.Add(new BoardDataProblem(BoardProblemLevel.Warning, code, subject, message, sheet, index, column));

            // ###########################################################################################
            // A file a row names: named at all, then - in Everything - shaped and typed as the
            // server will accept, then there and spelled right. The server's own checks of shape and
            // type are separate classes; they are CALLED here, never restated. One problem per cell:
            // a path that is wrongly shaped is not also reported missing.
            // ###########################################################################################
            public void CheckFileReference(
                string? reference, string description, string sheet, int index, string column, bool isRecording = false, bool isScreen = false)
            {
                if (string.IsNullOrWhiteSpace(reference))
                {
                    this.Error("file.unreferenced", description, $"The {description} does not name a file.", sheet, index, column);
                    return;
                }

                if (!isRecording && OscilloscopeRecording.IsRecording(reference))
                {
                    this.Error(
                        "recording.elsewhere",
                        reference,
                        $"The {description} names [{reference}], an oscilloscope recording. Only a baseline's Recording can name one.",
                        sheet, index, column);
                    return;
                }

                // The board's deep capture screens, the same (2026-12-08): only a baseline's own column names them.
                if (!isScreen && RecordingScreen.IsScreensFile(reference))
                {
                    this.Error(
                        "recording.elsewhere",
                        reference,
                        $"The {description} names [{reference}], the board's deep capture screens. Only a baseline's Recording screen can name it.",
                        sheet, index, column);
                    return;
                }

                if (this.Scope == BoardCheckScope.Everything)
                {
                    if (!SubmissionPathRules.IsSafelyShaped(reference, out string shapeReason))
                    {
                        this.Error("path.rejected", reference, shapeReason, sheet, index, column);
                        return;
                    }

                    if (!SubmissionFileRules.TryCheckName(reference, out string nameCode, out string nameReason))
                    {
                        this.Error(nameCode, reference, nameReason, sheet, index, column);
                        return;
                    }
                }

                if (files is null)
                    return;

                BoardFileLookupResult found = files.Check(reference);

                if (found.State == BoardFileState.CaseDiffers)
                {
                    this.Error(
                        "file.case_mismatch",
                        reference,
                        $"The {description} names [{reference}], but the file {files.Where} is spelled " +
                        $"[{found.Actual}]. Capitalisation matters on the server even though it does not on " +
                        "Windows, so this would work for you and fail for everyone else.",
                        sheet, index, column);

                    return;
                }

                if (found.State == BoardFileState.Missing)
                {
                    this.Error(
                        "file.missing",
                        reference,
                        $"The {description} names [{reference}], which is not {files.Where}.",
                        sheet, index, column);
                }

                // Only this computer's lookup can say so; the server refuses it by what a manifest
                // declares, in these words (SubmissionFileRules; owner decision, 2026-11-02).
                if (found.State == BoardFileState.Empty)
                {
                    this.Error(SubmissionFileRules.EmptyFileCode, reference, SubmissionFileRules.EmptyFileMessage(reference), sheet, index, column);
                }
            }
        }
    }

    // ###########################################################################################
    // The sections the checks read - BoardData's, or a submission's (SubmissionRows), which carry
    // the same lists under the same names.
    //
    // Credits and Important signals are optional, as they were read by the local rules only until
    // 2026-11-01; since then a field they need is the server's rule too (CheckRequiredFields), so a
    // submission's rows carry them. CRT 4.0's pins and replacement parts (2026-10-25) are optional too,
    // null in a submission that does not carry them: their rules are local warnings, but for a pin past
    // its case (CheckPinsOnPackage), which is the server's as well. Regions (2026-11-01) are the regions
    // the board says it comes in - null, as a submission's rows say it, for "not said".
    // ###########################################################################################
    public sealed record BoardCheckRows(
        IReadOnlyList<BoardSchematicEntry> Schematics,
        IReadOnlyList<ComponentEntry> Components,
        IReadOnlyList<ComponentImageEntry> ComponentImages,
        IReadOnlyList<ComponentHighlightEntry> ComponentHighlights,
        IReadOnlyList<ComponentLocalFileEntry> ComponentLocalFiles,
        IReadOnlyList<BoardLocalFileEntry> BoardLocalFiles,
        IReadOnlyList<ComponentLinkEntry> ComponentLinks,
        IReadOnlyList<BoardLinkEntry> BoardLinks,
        IReadOnlyList<CreditEntry>? Credits = null,
        IReadOnlyList<KiCadImportantSignalEntry>? ImportantSignals = null,
        IReadOnlyList<ComponentPinEntry>? ComponentPins = null,
        IReadOnlyList<ComponentReplacementEntry>? ComponentReplacements = null,
        IReadOnlyList<string>? Regions = null,
        IReadOnlyList<RegionColorEntry>? RegionColors = null,
        PublishedCredits? PublishedCredits = null)
    {
        // ###########################################################################################
        // `PublishedCredits` (2026-11-14): the credits the board has published, which need no "Main contribution" while they
        // stand as published (BoardRowRequired). PublishedCredits.None for a board nothing is published of. NULL leaves the
        // main contribution unjudged - only a submission's finalise, whose rows were judged as it was created; every other
        // caller hands it over (From's `published`).
        // ###########################################################################################

        // `published` - the board's published credits, never left out by accident: null only where the main contribution is
        // not to be judged (above).
        public static BoardCheckRows From(BoardData board, PublishedCredits? published)
        {
            ArgumentNullException.ThrowIfNull(board);

            return new BoardCheckRows(
                board.Schematics, board.Components, board.ComponentImages, board.ComponentHighlights,
                board.ComponentLocalFiles, board.BoardLocalFiles, board.ComponentLinks, board.BoardLinks,
                board.Credits, board.KiCadImportantSignals, board.ComponentPins, board.ComponentReplacements, board.Regions, board.RegionColors,
                published);
        }

        public static BoardCheckRows From(SubmissionRows rows, PublishedCredits? published)
        {
            ArgumentNullException.ThrowIfNull(rows);

            return new BoardCheckRows(
                rows.Schematics, rows.Components, rows.ComponentImages, rows.ComponentHighlights,
                rows.ComponentLocalFiles, rows.BoardLocalFiles, rows.ComponentLinks, rows.BoardLinks,
                rows.Credits, rows.KiCadImportantSignals, rows.ComponentPins, rows.ComponentReplacements, rows.Regions, rows.RegionColors,
                published);
        }
    }
}
