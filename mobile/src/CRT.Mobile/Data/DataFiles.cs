using System.Text.Json.Serialization;

namespace CRT.Mobile.Data;

// ###########################################################################################
// THE MAIN FILE AND A BOARD FILE, AS FAR AS THIS APP READS THEM. The desktop CRT's
// CRT.Data/MainDocument.cs and BoardDocument.cs hold every field; System.Text.Json skips the
// ones not named here, so a field the desktop side adds later changes nothing in this app.
// A field is named here only once a page shows it.
//
// *** EVERY PROPERTY HAS A PLAIN SETTER, NEVER `init` (2026-12-11). *** The compiled reader
// (DataJson) sets an init-only property that the file leaves out to null, whatever its default
// says - and the desktop CRT leaves out many fields when they are empty ("package", "timeDiv",
// "regions"). A setter it only calls for a field that is there, so a missing one keeps its
// empty default.
// ###########################################################################################
public sealed class MainFile
{
    [JsonPropertyName("formatVersion")] public int FormatVersion { get; set; }
    [JsonPropertyName("boards")] public List<BoardListing> Boards { get; set; } = [];
}

// One board of the lists, top to bottom - its id is its folder, "Commodore/C64/250407".
public sealed class BoardListing
{
    [JsonPropertyName("boardId")] public string BoardId { get; set; } = string.Empty;
    [JsonPropertyName("hardwareName")] public string HardwareName { get; set; } = string.Empty;
    [JsonPropertyName("boardName")] public string BoardName { get; set; } = string.Empty;
    [JsonPropertyName("hardwareNotes")] public string HardwareNotes { get; set; } = string.Empty;
}

public sealed class BoardFile
{
    // The board's id - its folder, "Commodore/C64/250407" - as it was asked for (DataClient); not
    // in the file.
    [JsonIgnore] public string BoardId { get; set; } = string.Empty;

    [JsonPropertyName("formatVersion")] public int FormatVersion { get; set; }
    [JsonPropertyName("hardwareName")] public string HardwareName { get; set; } = string.Empty;
    [JsonPropertyName("boardName")] public string BoardName { get; set; } = string.Empty;
    // "2026-November-22" - as the board keeps it.
    [JsonPropertyName("revisionDate")] public string RevisionDate { get; set; } = string.Empty;
    // The regions the board comes in, when it names them; most boards leave it to their rows
    // (ComponentContent.RegionsOf).
    [JsonPropertyName("regions")] public List<string> Regions { get; set; } = [];
    // Colours of the board's own for some of its regions (Logic/RegionColours); written only when
    // a region has any.
    [JsonPropertyName("regionColors")] public List<RegionColorRow> RegionColors { get; set; } = [];
    [JsonPropertyName("schematics")] public List<SchematicRow> Schematics { get; set; } = [];
    [JsonPropertyName("components")] public List<ComponentRow> Components { get; set; } = [];
    // Pictures of components (rows naming no pin) and oscilloscope baselines (rows naming one):
    // one shape, two lists, as the desktop CRT splits them.
    [JsonPropertyName("componentImages")] public List<ComponentImageRow> ComponentImages { get; set; } = [];
    [JsonPropertyName("scopeBaselines")] public List<ComponentImageRow> ScopeBaselines { get; set; } = [];
    [JsonPropertyName("componentPins")] public List<ComponentPinRow> ComponentPins { get; set; } = [];
    [JsonPropertyName("componentReplacements")] public List<ComponentReplacementRow> ComponentReplacements { get; set; } = [];
    [JsonPropertyName("componentFiles")] public List<ComponentFileRow> ComponentFiles { get; set; } = [];
    [JsonPropertyName("componentLinks")] public List<ComponentLinkRow> ComponentLinks { get; set; } = [];
    [JsonPropertyName("boardFiles")] public List<BoardFileRow> BoardFiles { get; set; } = [];
    [JsonPropertyName("boardLinks")] public List<BoardLinkRow> BoardLinks { get; set; } = [];
    [JsonPropertyName("highlights")] public List<HighlightRow> Highlights { get; set; } = [];
    [JsonPropertyName("kiCadCalibrations")] public List<KiCadCalibrationRow> KiCadCalibrations { get; set; } = [];
    [JsonPropertyName("files")] public List<StoredFileRow> Files { get; set; } = [];
}

// A region's own colours: "#RRGGBB" for its background, and for its text - empty for the one
// that reads best on that background.
public sealed class RegionColorRow
{
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("background")] public string Background { get; set; } = string.Empty;
    [JsonPropertyName("text")] public string Text { get; set; } = string.Empty;
}

public sealed class SchematicRow
{
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    // A name from the board's `files` list, never a path.
    [JsonPropertyName("imageFile")] public string ImageFile { get; set; } = string.Empty;
    // "Red", "#FF8800"; blank for the desktop CRT's default (HighlightStyle).
    [JsonPropertyName("highlightColor")] public string HighlightColor { get; set; } = string.Empty;
    // "30%", "0.3" or "30"; blank for the default.
    [JsonPropertyName("highlightOpacity")] public string HighlightOpacity { get; set; } = string.Empty;
    // The KiCad view the picture shows ("250407_ - PCB Top", a sheet's name); blank: its own name
    // (KiCadProject.ViewFor).
    [JsonPropertyName("cadName")] public string CadName { get; set; } = string.Empty;
    // The KiCad traces' colours, this side's and the other side's; blank for TraceColours' rule.
    [JsonPropertyName("traceHighlightColor")] public string TraceHighlightColor { get; set; } = string.Empty;
    [JsonPropertyName("traceHighlightOpacity")] public string TraceHighlightOpacity { get; set; } = string.Empty;
    [JsonPropertyName("oppositeTraceHighlightColor")] public string OppositeTraceHighlightColor { get; set; } = string.Empty;
    [JsonPropertyName("oppositeTraceHighlightOpacity")] public string OppositeTraceHighlightOpacity { get; set; } = string.Empty;
}

// How one schematic picture lines up with its KiCad view (KiCad/Calibration.cs): offsets in the
// picture's pixels, scales as shares of its size.
public sealed class KiCadCalibrationRow
{
    [JsonPropertyName("schematic")] public string Schematic { get; set; } = string.Empty;
    [JsonPropertyName("offsetX")] public double OffsetX { get; set; }
    [JsonPropertyName("offsetY")] public double OffsetY { get; set; }
    [JsonPropertyName("scaleX")] public double ScaleX { get; set; } = 1.0;
    [JsonPropertyName("scaleY")] public double ScaleY { get; set; } = 1.0;
    [JsonPropertyName("mirrorX")] public bool MirrorX { get; set; }
    [JsonPropertyName("mirrorY")] public bool MirrorY { get; set; }
}

public sealed class ComponentRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("friendlyName")] public string FriendlyName { get; set; } = string.Empty;
    [JsonPropertyName("technicalNameOrValue")] public string TechnicalNameOrValue { get; set; } = string.Empty;
    [JsonPropertyName("partNumber")] public string PartNumber { get; set; } = string.Empty;
    [JsonPropertyName("category")] public string Category { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("description")] public string Description { get; set; } = string.Empty;
    // "DIP-40" - left out of the file when blank, as the next.
    [JsonPropertyName("package")] public string Package { get; set; } = string.Empty;
    [JsonPropertyName("purpose")] public string Purpose { get; set; } = string.Empty;
}

// A picture of a component, or - naming a pin - an oscilloscope baseline: what a known-good
// board shows on that pin, and how the scope was set to show it. A row with a recording but no
// file is a deep capture only the desktop CRT can draw; this app leaves it out.
public sealed class ComponentImageRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    // "2", or "2 [64K]" - pin 2, measured on a 64K machine.
    [JsonPropertyName("pin")] public string Pin { get; set; } = string.Empty;
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("expectedOscilloscopeReading")] public string ExpectedOscilloscopeReading { get; set; } = string.Empty;
    [JsonPropertyName("file")] public string File { get; set; } = string.Empty;
    [JsonPropertyName("note")] public string Note { get; set; } = string.Empty;
    [JsonPropertyName("timeDiv")] public string TimeDiv { get; set; } = string.Empty;
    [JsonPropertyName("voltsDiv")] public string VoltsDiv { get; set; } = string.Empty;
    [JsonPropertyName("triggerLevel")] public string TriggerLevel { get; set; } = string.Empty;
    [JsonPropertyName("machineState")] public string MachineState { get; set; } = string.Empty;
}

public sealed class ComponentPinRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("pin")] public string Pin { get; set; } = string.Empty;
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("direction")] public string Direction { get; set; } = string.Empty;
}

public sealed class ComponentReplacementRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("partNumber")] public string PartNumber { get; set; } = string.Empty;
    [JsonPropertyName("kind")] public string Kind { get; set; } = string.Empty;
    [JsonPropertyName("note")] public string Note { get; set; } = string.Empty;
}

// A file about a component - a datasheet, mostly. `file` is a name from the board's `files`.
public sealed class ComponentFileRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("file")] public string File { get; set; } = string.Empty;
}

public sealed class ComponentLinkRow
{
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("url")] public string Url { get; set; } = string.Empty;
}

// A file about the whole board. Only those of the "Scope measurements" category are shown yet -
// how the board's baselines were measured.
public sealed class BoardFileRow
{
    [JsonPropertyName("category")] public string Category { get; set; } = string.Empty;
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("file")] public string File { get; set; } = string.Empty;
}

// A link about the whole board - read for its region only, which counts towards the board's
// regions (ComponentContent.RegionsOf).
public sealed class BoardLinkRow
{
    [JsonPropertyName("region")] public string Region { get; set; } = string.Empty;
}

// One rectangle marking a component on a schematic, in the schematic image's own pixels.
public sealed class HighlightRow
{
    [JsonPropertyName("schematic")] public string Schematic { get; set; } = string.Empty;
    [JsonPropertyName("boardLabel")] public string BoardLabel { get; set; } = string.Empty;
    [JsonPropertyName("x")] public int X { get; set; }
    [JsonPropertyName("y")] public int Y { get; set; }
    [JsonPropertyName("width")] public int Width { get; set; }
    [JsonPropertyName("height")] public int Height { get; set; }
}

// One file of the board: the board's name for it, and the checksum its bytes are stored under.
public sealed class StoredFileRow
{
    [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
    [JsonPropertyName("sha256")] public string Sha256 { get; set; } = string.Empty;
}

// Compiled readers for the two files - no reflection, so nothing is lost when the iOS build
// trims the app.
[JsonSerializable(typeof(MainFile))]
[JsonSerializable(typeof(BoardFile))]
internal sealed partial class DataJson : JsonSerializerContext;
