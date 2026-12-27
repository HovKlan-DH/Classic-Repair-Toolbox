using System.Collections.Generic;
using System.Linq;

namespace Handlers.DataHandling
{
    public class BoardSchematicEntry
    {
        public string SchematicName { get; init; } = string.Empty;
        public string CadName { get; init; } = string.Empty;
        public string SchematicImageFile { get; init; } = string.Empty;
        public string SchematicHighlightColor { get; init; } = string.Empty;
        public string SchematicHighlightOpacity { get; init; } = string.Empty;
        public string OppositeTraceHighlightColor { get; init; } = string.Empty;
        public string ThumbnailHighlightColor { get; init; } = string.Empty;
        public string ThumbnailHighlightOpacity { get; init; } = string.Empty;

        // ###########################################################################################
        // How the KiCad traces are drawn on this picture (owner request, 2026-10-30: "be able to set
        // the 'this side' trace color + the opacity for 'this side' and 'other side' traces"). New in
        // CRT 4.0, never in the Excel generations, and blank means as before: this side's traces in
        // the highlight colour, both sides at the highlight opacity plus a quarter
        // (TraceColours.Resolve, the one rule the Schematics tab and the pane's previews draw by).
        // ###########################################################################################
        public string TraceHighlightColor { get; init; } = string.Empty;
        public string TraceHighlightOpacity { get; init; } = string.Empty;
        public string OppositeTraceHighlightOpacity { get; init; } = string.Empty;

        // This row with another CAD name and every other column as it was - what picking a KiCad
        // name in the "Schematic images" window writes (2026-10-10). A column left out of this
        // copy would be erased from the workbook, silently; BoardSchematicEntryTests compares
        // every property by reflection, so a new one cannot be forgotten here.
        public BoardSchematicEntry WithCadName(string cadName) => this.With(this.SchematicName, cadName);

        // This row under another schematic name - what renaming an image in the "Schematic images"
        // window writes (2026-10-10). Same rule as WithCadName.
        public BoardSchematicEntry WithSchematicName(string schematicName) => this.With(schematicName, this.CadName);

        // The colours a marked component is drawn in on this picture, as one value (CRT 4.0 step 2,
        // slice 4b - the component pane's Pictures). A method, not a property: the row's properties
        // are its columns (BoardDocumentMapping, BoardSchematicEntryTests count them by reflection).
        public PictureColours ReadColours() => new(
            this.SchematicHighlightColor,
            this.SchematicHighlightOpacity,
            this.OppositeTraceHighlightColor,
            this.ThumbnailHighlightColor,
            this.ThumbnailHighlightOpacity,
            this.TraceHighlightColor,
            this.TraceHighlightOpacity,
            this.OppositeTraceHighlightOpacity);

        // This row with other colours and every other column as it was. Same rule as WithCadName.
        public BoardSchematicEntry WithColours(PictureColours colours) => new()
        {
            SchematicName = this.SchematicName,
            CadName = this.CadName,
            SchematicImageFile = this.SchematicImageFile,
            SchematicHighlightColor = colours.HighlightColor,
            SchematicHighlightOpacity = colours.HighlightOpacity,
            OppositeTraceHighlightColor = colours.OppositeTraceColor,
            ThumbnailHighlightColor = colours.ThumbnailHighlightColor,
            ThumbnailHighlightOpacity = colours.ThumbnailHighlightOpacity,
            TraceHighlightColor = colours.TraceColor,
            TraceHighlightOpacity = colours.TraceOpacity,
            OppositeTraceHighlightOpacity = colours.OppositeTraceOpacity,
        };

        private BoardSchematicEntry With(string schematicName, string cadName) => new()
        {
            SchematicName = schematicName,
            CadName = cadName,
            SchematicImageFile = this.SchematicImageFile,
            SchematicHighlightColor = this.SchematicHighlightColor,
            SchematicHighlightOpacity = this.SchematicHighlightOpacity,
            OppositeTraceHighlightColor = this.OppositeTraceHighlightColor,
            ThumbnailHighlightColor = this.ThumbnailHighlightColor,
            ThumbnailHighlightOpacity = this.ThumbnailHighlightOpacity,
            TraceHighlightColor = this.TraceHighlightColor,
            TraceHighlightOpacity = this.TraceHighlightOpacity,
            OppositeTraceHighlightOpacity = this.OppositeTraceHighlightOpacity,
        };
    }

    public class ComponentEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string FriendlyName { get; init; } = string.Empty;
        public string TechnicalNameOrValue { get; init; } = string.Empty;
        public string PartNumber { get; init; } = string.Empty;
        public string Category { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string Description { get; init; } = string.Empty;

        // ###########################################################################################
        // New in CRT 4.0 (step 2, 2026-10-25 - the plan's component pane: "Pick a package"). Never in the
        // Excel generations: a board file writes it only when it is filled. The chip's case, "DIP-40"
        // (ComponentVocabulary.Packages offers the usual ones); the pins are rows of their own
        // (ComponentPinEntry). Repair notes beside it went on 2026-11-02 (owner request: "no need for
        // it") - no released CRT ever read them.
        // ###########################################################################################
        public string Package { get; init; } = string.Empty;

        // ###########################################################################################
        // WHAT THE COMPONENT IS THERE FOR, as a note with formatting (owner request, 2026-11-09: "a new textfield (with
        // formatting possibility) named "Purpose or note", and the idea is then that the user can give a text describing
        // the purpose of this component - why is it there etc."). Never in the Excel generations; a board file writes it
        // only when it is filled. Shown in the component popup.
        // ###########################################################################################
        [RichNoteMarkup]
        public string Purpose { get; init; } = string.Empty;

        // This row of a relabelled component, every other value as it was. BoardSchematicEntryTests
        // compares every property by reflection.
        public ComponentEntry WithBoardLabel(string boardLabel) => this.With(boardLabel, this.Region, this.Category);

        // This row in another region - a component told apart per region, or no longer.
        public ComponentEntry WithRegion(string region) => this.With(this.BoardLabel, region, this.Category);

        // This row under another category (BoardCategoryEdits).
        public ComponentEntry WithCategory(string category) => this.With(this.BoardLabel, this.Region, category);

        private ComponentEntry With(string boardLabel, string region, string category) => new()
        {
            BoardLabel = boardLabel,
            FriendlyName = this.FriendlyName,
            TechnicalNameOrValue = this.TechnicalNameOrValue,
            PartNumber = this.PartNumber,
            Category = category,
            Region = region,
            Description = this.Description,
            Package = this.Package,
            Purpose = this.Purpose,
        };
    }

    public class ComponentImageEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string Pin { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string ExpectedOscilloscopeReading { get; init; } = string.Empty;
        public string File { get; init; } = string.Empty;

        // A note with formatting (RichNote) - written in the component pane's RichNoteTextBox.
        [RichNoteMarkup]
        public string Note { get; init; } = string.Empty;

        public string TimeDiv { get; init; } = string.Empty;
        public string VoltsDiv { get; init; } = string.Empty;
        public string TriggerLevelVolts { get; init; } = string.Empty;

        // ###########################################################################################
        // A SCOPE BASELINE's condition, new in CRT 4.0 (step 2, 2026-10-25): what the machine was doing
        // ("READY prompt, nothing pressed"). A picture leaves it empty, and a board file writes it only
        // when it is filled. Where a baseline comes from went on 2026-11-01 (owner request: "no need for
        // it") - no released CRT ever read it.
        // ###########################################################################################
        public string MachineState { get; init; } = string.Empty;

        // ###########################################################################################
        // A SCOPE BASELINE's recording (2026-12-02) - the points themselves, a file of the board ("....crtrec",
        // OscilloscopeRecording) - beside its picture or in place of one. A picture leaves it empty, and a board file
        // writes it only when it is filled.
        // ###########################################################################################
        public string Recording { get; init; } = string.Empty;

        // The view its picture is drawn of the recording by (RecordingView, 2026-12-02) - "" as captured, and with no recording.
        public string ThumbnailView { get; init; } = string.Empty;

        // ###########################################################################################
        // ITS SCREEN AS DATA (2026-12-08; RecordingScreen): the board's file of its deep captures' screens (RecordingScreen.FileName),
        // named here once that file holds this capture's - downloaded by everybody, where its recording may not be. Its entry is found by
        // the recording and view, so another of either finds none until the file is made again. Made, so no change of its own; empty
        // with no recording.
        // ###########################################################################################
        [NoChangeOfItsOwn]
        public string RecordingScreen { get; init; } = string.Empty;

        // This row of a relabelled component, every other value as it was. BoardSchematicEntryTests
        // compares every property by reflection.
        public ComponentImageEntry WithBoardLabel(string boardLabel) => this.FiledAs(boardLabel, this.Region, this.File);

        // This row with another expected reading (ReadingWords), every other value as it was.
        public ComponentImageEntry WithExpectedReading(string reading) => this.With(this.BoardLabel, this.Region, this.File, reading);

        // This row under another label and region, citing another file (ComponentClone).
        public ComponentImageEntry FiledAs(string boardLabel, string region, string file) => this.With(boardLabel, region, file, this.ExpectedOscilloscopeReading);

        // This baseline with another image and the oscilloscope's settings it was captured with, every other value as it was (a
        // capture from the oscilloscope - BaselineSettingWords.Captured) - but its recording, which was of the capture before.
        public ComponentImageEntry WithCapture(string file, string timeDiv, string voltsDiv, string triggerLevelVolts) =>
            this.With(
                this.BoardLabel, this.Region, file, this.ExpectedOscilloscopeReading, timeDiv, voltsDiv, triggerLevelVolts, recording: string.Empty);

        // This row with another recording, every other value as it was - but with none, the view of it goes too.
        public ComponentImageEntry WithRecording(string recording) =>
            this.With(this.BoardLabel, this.Region, this.File, this.ExpectedOscilloscopeReading, recording: recording);

        // This row with its picture drawn of another view of its recording, every other value as it was.
        public ComponentImageEntry WithThumbnailView(string thumbnailView) =>
            this.With(this.BoardLabel, this.Region, this.File, this.ExpectedOscilloscopeReading, thumbnailView: thumbnailView);

        // This row naming the board's deep capture screens (RecordingScreen.FileName), or none, every other value as it was.
        public ComponentImageEntry WithRecordingScreen(string recordingScreen) =>
            this.With(this.BoardLabel, this.Region, this.File, this.ExpectedOscilloscopeReading, recordingScreen: recordingScreen);

        // The one copy of the row's every value - a new column is added here once (code review, 2026-11-17).
        private ComponentImageEntry With(
            string boardLabel,
            string region,
            string file,
            string reading,
            string? timeDiv = null,
            string? voltsDiv = null,
            string? triggerLevelVolts = null,
            string? recording = null,
            string? thumbnailView = null,
            string? recordingScreen = null)
        {
            string recordingNow = recording ?? this.Recording;
            string viewNow = string.IsNullOrWhiteSpace(recordingNow) ? string.Empty : thumbnailView ?? this.ThumbnailView;

            return new()
            {
                BoardLabel = boardLabel,
                Region = region,
                Pin = this.Pin,
                Name = this.Name,
                ExpectedOscilloscopeReading = reading,
                File = file,
                Note = this.Note,
                TimeDiv = timeDiv ?? this.TimeDiv,
                VoltsDiv = voltsDiv ?? this.VoltsDiv,
                TriggerLevelVolts = triggerLevelVolts ?? this.TriggerLevelVolts,
                MachineState = this.MachineState,
                Recording = recordingNow,
                ThumbnailView = viewNow,
                RecordingScreen = string.IsNullOrWhiteSpace(recordingNow) ? string.Empty : recordingScreen ?? this.RecordingScreen,
            };
        }
    }

    // ###########################################################################################
    // ONE PIN OF A COMPONENT - new in CRT 4.0 (step 2, 2026-10-25 - the plan's Pinout: "name the
    // pins: number, signal name, direction"). Pin is its number on the case ("1", "40"), Name the
    // signal ("VCC", "/RESET"), Direction one of ComponentVocabulary.PinDirections. A pin is
    // filed by label and region, as a component's pictures are: a blank region is every region.
    // ###########################################################################################
    public class ComponentPinEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string Pin { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string Direction { get; init; } = string.Empty;

        // This pin of a relabelled component, or in another region - every other value as it was.
        public ComponentPinEntry WithBoardLabel(string boardLabel) => this.With(boardLabel, this.Region, this.Name, this.Direction);

        public ComponentPinEntry WithRegion(string region) => this.With(this.BoardLabel, region, this.Name, this.Direction);

        // This pin with another direction (the conversion's datasheet directions), or another name and direction (a name or
        // direction filled in) - every other value as it was. BoardSchematicEntryTests compares every property by reflection.
        public ComponentPinEntry WithDirection(string direction) => this.With(this.BoardLabel, this.Region, this.Name, direction);

        public ComponentPinEntry WithNameAndDirection(string name, string direction) => this.With(this.BoardLabel, this.Region, name, direction);

        // The one copy of the row's every value - a new column is added here once (code review, 2026-11-17).
        private ComponentPinEntry With(string boardLabel, string region, string name, string direction) => new()
        {
            BoardLabel = boardLabel,
            Region = region,
            Pin = this.Pin,
            Name = name,
            Direction = direction,
        };
    }

    // ###########################################################################################
    // A PART THAT CAN STAND IN FOR A COMPONENT - new in CRT 4.0 (step 2, 2026-10-25). Kind is one of
    // ComponentVocabulary.ReplacementKinds; Note is free text of several lines - what has to be done for
    // one that is not a drop-in, where the advice comes from (owner request, 2026-11-01: one "Note" in
    // place of "What to change" and "Where the advice comes from"; no released CRT ever read those two).
    // ###########################################################################################
    public class ComponentReplacementEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string PartNumber { get; init; } = string.Empty;
        public string Kind { get; init; } = string.Empty;
        public string Note { get; init; } = string.Empty;

        // This part of a relabelled component, every other value as it was.
        public ComponentReplacementEntry WithBoardLabel(string boardLabel) => this.FiledAs(boardLabel, this.Region);

        // This part under another label and region (ComponentClone).
        public ComponentReplacementEntry FiledAs(string boardLabel, string region) => new()
        {
            BoardLabel = boardLabel,
            Region = region,
            PartNumber = this.PartNumber,
            Kind = this.Kind,
            Note = this.Note,
        };
    }

    public class ComponentHighlightEntry
    {
        public string SchematicName { get; init; } = string.Empty;
        public string BoardLabel { get; init; } = string.Empty;
        public string X { get; init; } = string.Empty;
        public string Y { get; init; } = string.Empty;
        public string Width { get; init; } = string.Empty;
        public string Height { get; init; } = string.Empty;

        // This rectangle on a renamed schematic, every other value as it was (2026-10-10).
        // BoardSchematicEntryTests compares every property by reflection.
        public ComponentHighlightEntry WithSchematicName(string schematicName) => new()
        {
            SchematicName = schematicName,
            BoardLabel = this.BoardLabel,
            X = this.X,
            Y = this.Y,
            Width = this.Width,
            Height = this.Height,
        };

        // This row where `other` lies, every other value as it was - KiCad aligned again (owner request,
        // 2026-11-01; KiCadFootprintMarks.Realigned).
        public ComponentHighlightEntry WithRectangleOf(ComponentHighlightEntry other) => new()
        {
            SchematicName = this.SchematicName,
            BoardLabel = this.BoardLabel,
            X = other.X,
            Y = other.Y,
            Width = other.Width,
            Height = other.Height,
        };

        // This rectangle on a relabelled component, every other value as it was (ComponentRelabel,
        // code review 2026-10-13).
        public ComponentHighlightEntry WithBoardLabel(string boardLabel) => new()
        {
            SchematicName = this.SchematicName,
            BoardLabel = boardLabel,
            X = this.X,
            Y = this.Y,
            Width = this.Width,
            Height = this.Height,
        };
    }

    // ###########################################################################################
    // A FILE OR A LINK, OF A COMPONENT OR OF THE BOARD, CAN BE OF ONE REGION (owner request, 2026-11-02:
    // "a new column with the region, as this data could maybe be regionalized"). New in CRT 4.0, never in
    // the Excel generations: a blank region is every region, and a board file writes it only when filled.
    // ###########################################################################################
    public class ComponentLocalFileEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string File { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;

        // This file of a relabelled component, every other value as it was.
        public ComponentLocalFileEntry WithBoardLabel(string boardLabel) => this.FiledAs(boardLabel, this.Region, this.File);

        // This file under another label and region, citing another file (ComponentClone).
        public ComponentLocalFileEntry FiledAs(string boardLabel, string region, string file) => new() { BoardLabel = boardLabel, Name = this.Name, File = file, Region = region };
    }

    public class ComponentLinkEntry
    {
        public string BoardLabel { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string Url { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;

        // This link of a relabelled component, every other value as it was.
        public ComponentLinkEntry WithBoardLabel(string boardLabel) => this.FiledAs(boardLabel, this.Region);

        // This link under another label and region (ComponentClone).
        public ComponentLinkEntry FiledAs(string boardLabel, string region) => new() { BoardLabel = boardLabel, Name = this.Name, Url = this.Url, Region = region };
    }

    // A board's file and a board's link carry a Note of several lines - what the file or link is about
    // (owner request, 2026-11-06), shown in the "Resources" tab. Not on a component's files and links.
    public class BoardLocalFileEntry
    {
        public string Category { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string File { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string Note { get; init; } = string.Empty;
    }

    public class BoardLinkEntry
    {
        public string Category { get; init; } = string.Empty;
        public string Name { get; init; } = string.Empty;
        public string Url { get; init; } = string.Empty;
        public string Region { get; init; } = string.Empty;
        public string Note { get; init; } = string.Empty;
    }

    public class CreditEntry
    {
        public string Category { get; init; } = string.Empty;
        public string SubCategory { get; init; } = string.Empty;
        public string NameOrHandle { get; init; } = string.Empty;
        public string Contact { get; init; } = string.Empty;

        // ###########################################################################################
        // *** WHAT THE CONTRIBUTION WAS, AND WHEN IT WAS PUBLISHED (owner request, 2026-11-14: "two more columns named "Main
        // contribution" and "Date" ... we get a cronological order and a little more details on what has been done"). ***
        // The main contribution is a note with formatting, written by the contributor and changed by a maintainer if need be,
        // REQUIRED on every credit not on the published board as it is (BoardRowRequired; owner decision: "New credits only"
        // - none of the credits published before it has one). The date is the SERVER'S: empty in a draft, stamped as the
        // credit is published (PublishMerge; owner decision: "Set by the server at publish"), and none on a credit from before
        // the history (owner decision, 2026-11-15: "the existing credits should actually have NO date at all - but all new
        // credits must have it set"). The credits are kept oldest first, the undated before the dated (CreditOrder).
        // ###########################################################################################
        [RichNoteMarkup]
        public string MainContribution { get; init; } = string.Empty;

        [SetWhenPublished]
        public string Date { get; init; } = string.Empty;

        // This credit for what is now called `subCategory` - a schematic image renamed (SchematicRename).
        public CreditEntry WithSubCategory(string subCategory) => this.With(subCategory: subCategory);

        // This credit published on `date` (PublishMerge).
        public CreditEntry WithDate(string date) => this.With(date: date);

        private CreditEntry With(string? subCategory = null, string? date = null) => new()
        {
            Category = this.Category,
            SubCategory = subCategory ?? this.SubCategory,
            NameOrHandle = this.NameOrHandle,
            Contact = this.Contact,
            MainContribution = this.MainContribution,
            Date = date ?? this.Date,
        };
    }

    public class KiCadImportantSignalEntry
    {
        public string DisplayName { get; init; } = string.Empty;
        public string KiCadNetName { get; init; } = string.Empty;
    }

    // ###########################################################################################
    // One schematic's KiCad trace-overlay calibration - the offset/scale/mirror box that maps the
    // schematic image onto the KiCad board's own coordinate space. Mirrors
    // BoardComponentHighlightStorage.TryLoadKiCadCalibration/SaveKiCadCalibration's own field
    // shape, which stores this under a separate "KiCad calibration points" JSON root rather than
    // as a BoardData section - added here as a BoardDraft section only (session 2c task 8's KiCad
    // calibration piece); BoardDataReader does not yet load this as part of an official BoardData
    // read, so it is not populated by the ordinary board-load path today. See
    // Handlers/Geometry/KiCadCalibrationGeometry.cs for why mirroring is edge ORDERING
    // (Left/Right/Top/Bottom as doubles) rather than a separate flag - the same reasoning applies
    // here, and this entry stores the same four edges plus the two derived mirror flags the
    // existing JSON format already persists.
    // ###########################################################################################
    public class KiCadCalibrationEntry
    {
        public string SchematicName { get; init; } = string.Empty;
        public string CadName { get; init; } = string.Empty;
        public double OffsetX { get; init; }
        public double OffsetY { get; init; }
        public double ScaleX { get; init; } = 1.0;
        public double ScaleY { get; init; } = 1.0;
        public bool MirrorX { get; init; }
        public bool MirrorY { get; init; }

        // This calibration filed under a renamed schematic, every other value as it was
        // (2026-10-10). BoardSchematicEntryTests compares every property by reflection.
        public KiCadCalibrationEntry WithSchematicName(string schematicName) => new()
        {
            SchematicName = schematicName,
            CadName = this.CadName,
            OffsetX = this.OffsetX,
            OffsetY = this.OffsetY,
            ScaleX = this.ScaleX,
            ScaleY = this.ScaleY,
            MirrorX = this.MirrorX,
            MirrorY = this.MirrorY,
        };
    }

    // ###########################################################################################
    // Container for all data loaded from a board-specific Excel file.
    // IsLoaded is true only when the file was read successfully.
    // ###########################################################################################
    public class BoardData
    {
        public string RevisionDate { get; init; } = string.Empty;

        // ###########################################################################################
        // The hardware and board as the workbook's own preamble names them ("Commodore 64",
        // "250407") - added 2026-09-23 so a written workbook can reproduce that header block.
        //
        // *** READ FOR PRESENTATION ONLY. NOTHING IN THE APPLICATION KEYS OFF THEM. *** Which
        // board a board belongs to is decided by its ExcelDataFile path everywhere it matters, so
        // these are the human-facing caption at the top of each sheet and nothing more. They are
        // carried on BoardData rather than passed to the writer separately because the writer
        // already receives the board and every caller would otherwise have to find the names
        // itself - four call sites, each with a different idea of where to look.
        //
        // Empty for a board whose preamble does not carry them, which the writer then simply
        // omits rather than emitting "# Hardware: ".
        // ###########################################################################################
        public string HardwareName { get; init; } = string.Empty;

        public string BoardName { get; init; } = string.Empty;

        public List<BoardSchematicEntry> Schematics { get; init; } = new();
        public List<ComponentEntry> Components { get; init; } = new();
        public List<ComponentImageEntry> ComponentImages { get; init; } = new();
        public List<ComponentHighlightEntry> ComponentHighlights { get; init; } = new();
        public List<ComponentLocalFileEntry> ComponentLocalFiles { get; init; } = new();
        public List<ComponentLinkEntry> ComponentLinks { get; init; } = new();
        public List<BoardLocalFileEntry> BoardLocalFiles { get; init; } = new();
        public List<BoardLinkEntry> BoardLinks { get; init; } = new();
        public List<CreditEntry> Credits { get; init; } = new();
        public List<KiCadImportantSignalEntry> KiCadImportantSignals { get; init; } = new();

        // ###########################################################################################
        // New in CRT 4.0 (step 2, 2026-10-25): each component's pins and replacement parts.
        //
        // *** A BOARD COPIED BY HAND NAMES EVERY ONE OF THESE. *** BoardData is copied by listing its
        // properties, and a list left out of a copy is dropped without a sound - BoardDataCaptionTests
        // fails on a copy that carries the board's sections without all of them.
        // ###########################################################################################
        public List<ComponentPinEntry> ComponentPins { get; init; } = new();
        public List<ComponentReplacementEntry> ComponentReplacements { get; init; } = new();

        // ###########################################################################################
        // The regions this board says it comes in - PAL and NTSC, or none (owner decisions, 2026-11-01).
        // Ask BoardRegions.Has, never this: empty on a board that has not said, whose rows then decide.
        // ###########################################################################################
        public List<string> Regions { get; init; } = new();

        // Each region's own colors, where it has any (owner request, 2026-11-11; RegionColors) - in the board's order of regions.
        public List<RegionColorEntry> RegionColors { get; init; } = new();

        // ###########################################################################################
        // The same board with a different revision date - used by the publish, which stamps the
        // date it actually published on (added 2026-09-23).
        //
        // *** THE LISTS ARE SHARED, NOT COPIED, and that is safe HERE for one specific reason: ***
        // every writer in this codebase builds a NEW BoardData rather than mutating one, so no
        // caller holds a board whose rows can change underneath it. A deep copy would duplicate
        // upwards of 1,500 rows for a one-string change. If that convention ever stops holding,
        // this is the method to revisit.
        // ###########################################################################################
        public BoardData WithRevisionDate(string revisionDate) => new()
        {
            RevisionDate = revisionDate ?? string.Empty,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };

        // ###########################################################################################
        // The same board with a different Schematics list - importing, removing or reordering
        // board images (BoardFilesWindow). Lists shared, as WithRevisionDate's are.
        //
        // *** IT EXISTS BECAUSE THAT WINDOW'S OWN COPY DROPPED THE CAPTION (2026-09-27). *** It
        // listed the sections by hand and left out HardwareName and BoardName, so every image
        // import or removal wrote the draft back without its "# Hardware:" / "# Board:" lines - the
        // caption a brand-new board was already reported once for missing (see DraftSeeder).
        // A copy here sits beside the other two, where a new property is seen by whoever adds it.
        // ###########################################################################################
        public BoardData WithSchematics(List<BoardSchematicEntry> schematics) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = schematics ?? new(),
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };

        // The same board under another "# Hardware:" / "# Board:" caption - the publish, for a board
        // whose caption it has to supply (PublishMerge.CaptionedAs). Lists shared, as
        // WithRevisionDate's are.
        public BoardData WithCaption(string hardwareName, string boardName) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = hardwareName ?? string.Empty,
            BoardName = boardName ?? string.Empty,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };

        // ###########################################################################################
        // The same board with some of a component's sections replaced - the component pane's edits
        // (ComponentPaneEdits, CRT 4.0 step 2). A null list keeps the board's own. Lists shared, as
        // WithRevisionDate's are.
        // ###########################################################################################
        public BoardData WithComponentSections(
            List<ComponentEntry>? components = null,
            List<ComponentImageEntry>? componentImages = null,
            List<ComponentLocalFileEntry>? componentLocalFiles = null,
            List<ComponentLinkEntry>? componentLinks = null,
            List<ComponentPinEntry>? componentPins = null,
            List<ComponentReplacementEntry>? componentReplacements = null) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = components ?? this.Components,
            ComponentImages = componentImages ?? this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = componentLocalFiles ?? this.ComponentLocalFiles,
            ComponentLinks = componentLinks ?? this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = componentPins ?? this.ComponentPins,
            ComponentReplacements = componentReplacements ?? this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };

        // The same board saying it comes in other regions (BoardRegions.WithRegions). Lists shared, as
        // WithRevisionDate's are.
        public BoardData WithRegions(List<string> regions) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = regions ?? new(),
            RegionColors = this.RegionColors,
        };

        // The same board with its regions in other colors (RegionColors.WithColors). Lists shared, as WithRevisionDate's are.
        public BoardData WithRegionColors(List<RegionColorEntry> regionColors) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = regionColors ?? new(),
        };

        // ###########################################################################################
        // The same board with some of its own sections replaced - the component pane's board parts
        // (BoardPartEdits, CRT 4.0 step 2 slice 4a). A null list keeps the board's own. Lists shared,
        // as WithRevisionDate's are.
        // ###########################################################################################
        public BoardData WithBoardSections(
            List<BoardLocalFileEntry>? boardLocalFiles = null,
            List<BoardLinkEntry>? boardLinks = null,
            List<CreditEntry>? credits = null,
            List<KiCadImportantSignalEntry>? kiCadImportantSignals = null) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = this.ComponentHighlights,
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = boardLocalFiles ?? this.BoardLocalFiles,
            BoardLinks = boardLinks ?? this.BoardLinks,
            Credits = credits ?? this.Credits,
            KiCadImportantSignals = kiCadImportantSignals ?? this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };

        // The same board with different highlights - used when a save drops the highlights of a
        // deleted component (BoardTableDocument.ApplyTo). Lists shared, as WithRevisionDate's are.
        public BoardData WithComponentHighlights(List<ComponentHighlightEntry> highlights) => new()
        {
            RevisionDate = this.RevisionDate,
            HardwareName = this.HardwareName,
            BoardName = this.BoardName,
            Schematics = this.Schematics,
            Components = this.Components,
            ComponentImages = this.ComponentImages,
            ComponentHighlights = highlights ?? new(),
            ComponentLocalFiles = this.ComponentLocalFiles,
            ComponentLinks = this.ComponentLinks,
            BoardLocalFiles = this.BoardLocalFiles,
            BoardLinks = this.BoardLinks,
            Credits = this.Credits,
            KiCadImportantSignals = this.KiCadImportantSignals,
            ComponentPins = this.ComponentPins,
            ComponentReplacements = this.ComponentReplacements,
            Regions = this.Regions,
            RegionColors = this.RegionColors,
        };
    }

    public class OscilloscopeEntry
    {
        public string Brand { get; init; } = string.Empty;
        public string SeriesOrModel { get; init; } = string.Empty;
        public string Port { get; init; } = string.Empty;

        public string Identify { get; init; } = string.Empty;
        public string DrainErrorQueue { get; init; } = string.Empty;
        public string OperationComplete { get; init; } = string.Empty;
        public string ClearStatistics { get; init; } = string.Empty;
        public string QueryActiveTrigger { get; init; } = string.Empty;

        public string Stop { get; init; } = string.Empty;
        public string Single { get; init; } = string.Empty;
        public string Run { get; init; } = string.Empty;

        public string QueryTriggerMode { get; init; } = string.Empty;
        public string QueryTriggerLevel { get; init; } = string.Empty;
        public string SetTriggerLevel { get; init; } = string.Empty;

        public string QueryTimeDiv { get; init; } = string.Empty;
        public string SetTimeDiv { get; init; } = string.Empty;
        public string QueryVoltsDiv { get; init; } = string.Empty;
        public string SetVoltsDiv { get; init; } = string.Empty;

        public string DumpImage { get; init; } = string.Empty;

        public string TimeDivList { get; init; } = string.Empty;
        public string VoltsDivList { get; init; } = string.Empty;
        public string DebounceTime { get; init; } = string.Empty;

        // A deep capture of the model's own memory (MainDocument.OscilloscopeRow; the deep capture plan, 2026-12-01).
        public string WaveformReading { get; init; } = string.Empty;
        public string MemoryDepths { get; init; } = string.Empty;
        public string ScreenDivisionsDown { get; init; } = string.Empty;
        public string FastestSampleRate { get; init; } = string.Empty;
        public string PointsPerRead { get; init; } = string.Empty;
        public string ForceTrigger { get; init; } = string.Empty;

        // What it triggers on, by its own commands (MainDocument.OscilloscopeRow; owner request, 2026-12-04).
        public string QueryTriggerEdge { get; init; } = string.Empty;
        public string TriggerRisingEdge { get; init; } = string.Empty;
        public string TriggerFallingEdge { get; init; } = string.Empty;
        public string QueryPulseTrigger { get; init; } = string.Empty;
        public string QueryPulseWidthLonger { get; init; } = string.Empty;
        public string QueryPulseWidthShorter { get; init; } = string.Empty;
        public string TriggerHighPulseLonger { get; init; } = string.Empty;
        public string TriggerHighPulseShorter { get; init; } = string.Empty;
        public string TriggerLowPulseLonger { get; init; } = string.Empty;
        public string TriggerLowPulseShorter { get; init; } = string.Empty;
        public string QueryPulseTriggerLevel { get; init; } = string.Empty;
        public string SetPulseTriggerLevel { get; init; } = string.Empty;

        // Every other command a deep capture sends (MainDocument.OscilloscopeRow; owner request, 2026-12-04: "do not use any builtin commands").
        public string QueryEdgeTriggerSource { get; init; } = string.Empty;
        public string EdgeTriggerOnChannel1 { get; init; } = string.Empty;
        public string QueryPulseTriggerSource { get; init; } = string.Empty;
        public string PulseTriggerOnChannel1 { get; init; } = string.Empty;
        public string QueryMemoryDepth { get; init; } = string.Empty;
        public string SetMemoryDepth { get; init; } = string.Empty;
        public string QuerySampleRate { get; init; } = string.Empty;
        public string QueryTriggerSweep { get; init; } = string.Empty;
        public string SetTriggerSweep { get; init; } = string.Empty;
        public string QueryTimeOffset { get; init; } = string.Empty;
        public string QueryChannelShown { get; init; } = string.Empty;
        public string QueryChannelOffset { get; init; } = string.Empty;
        public string SetChannelOffset { get; init; } = string.Empty;
        public string QueryChannelCoupling { get; init; } = string.Empty;
        public string QueryWaveformSource { get; init; } = string.Empty;
        public string SetWaveformSource { get; init; } = string.Empty;
        public string WaveformFromChannel1 { get; init; } = string.Empty;
        public string QueryWaveformMode { get; init; } = string.Empty;
        public string SetWaveformMode { get; init; } = string.Empty;
        public string WaveformFromScreen { get; init; } = string.Empty;
        public string WaveformFromMemory { get; init; } = string.Empty;
        public string QueryWaveformFormat { get; init; } = string.Empty;
        public string SetWaveformFormat { get; init; } = string.Empty;
        public string WaveformAsBytes { get; init; } = string.Empty;
        public string QueryWaveformStart { get; init; } = string.Empty;
        public string SetWaveformStart { get; init; } = string.Empty;
        public string QueryWaveformStop { get; init; } = string.Empty;
        public string SetWaveformStop { get; init; } = string.Empty;
        public string QueryWaveformPreamble { get; init; } = string.Empty;
        public string QueryWaveformData { get; init; } = string.Empty;
        public string QueryCounterSource { get; init; } = string.Empty;
        public string QueryCounterValue { get; init; } = string.Empty;

        // A model of the user's own (OwnOscilloscopeFile) - the Oscilloscope tab edits only those.
        public bool IsOwn { get; init; }

        // The main file's row this entry was made from (From) - every value of the model by the main
        // file's own names (OscilloscopeModelValues.Of), what "Submit this model" says the suite went
        // through on. Rows are copied when changed, never changed in place.
        public MainDocument.OscilloscopeRow? Row { get; init; }

        // Every text value of the main file's row with the entry's property of the same name - what From
        // copies, and ValueOf reads. A row value with no entry property of its name is left out here,
        // and OscilloscopeEntryTests fails on it.
        private static readonly IReadOnlyList<(System.Reflection.PropertyInfo Row, System.Reflection.PropertyInfo Entry)> RowValues =
            typeof(MainDocument.OscilloscopeRow)
                .GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
                .Where(property => property.PropertyType == typeof(string))
                .Select(property => (Row: property, Entry: typeof(OscilloscopeEntry).GetProperty(property.Name)))
                .Where(pair => pair.Entry is { PropertyType: var type } && type == typeof(string))
                .Select(pair => (pair.Row, pair.Entry!))
                .ToList();

        // The entry's property of each value by the main file's name for it (OscilloscopeModelValues).
        private static readonly IReadOnlyDictionary<string, System.Reflection.PropertyInfo> ByValueName =
            OscilloscopeModelValues.Names
                .Select(name => (Name: name, Entry: typeof(OscilloscopeEntry).GetProperty(OscilloscopeModelValues.PropertyOf(name).Name)))
                .Where(pair => pair.Entry is not null)
                .ToDictionary(pair => pair.Name, pair => pair.Entry!, System.StringComparer.Ordinal);

        // ###########################################################################################
        // One model of the main file, as the Oscilloscope tab takes it - the published list's and
        // the user's own alike, and the model editor's Try it on the model as it is being edited.
        // EVERY value of the row is copied, by its property's name - never a list of them here (code
        // review, 2026-10-29: OscilloscopeModelValues is the one map of a model's values).
        // ###########################################################################################
        public static OscilloscopeEntry From(MainDocument.OscilloscopeRow scope, bool isOwn = false)
        {
            System.ArgumentNullException.ThrowIfNull(scope);

            var entry = new OscilloscopeEntry { IsOwn = isOwn, Row = scope };

            foreach ((System.Reflection.PropertyInfo row, System.Reflection.PropertyInfo own) in OscilloscopeEntry.RowValues)
            {
                own.SetValue(entry, (string?)row.GetValue(scope) ?? string.Empty);
            }

            return entry;
        }

        // The value the main file names `name` ("identify", "dumpImage" ... - OscilloscopeModelValues)
        // - what ScopeCommandResolver sends for a command.
        public string ValueOf(string name) =>
            OscilloscopeEntry.ByValueName.TryGetValue(name, out System.Reflection.PropertyInfo? property)
                ? (string?)property.GetValue(this) ?? string.Empty
                : throw new System.ArgumentOutOfRangeException(nameof(name), name, "No value of an oscilloscope model goes by this name.");
    }
}