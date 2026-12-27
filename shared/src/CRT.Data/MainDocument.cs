using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // THE MAIN FILE OF THE CRT 4.0 DATA TREE - "Classic-Repair-Toolbox.v4.0.0.json"
    // (DataTreeLayout), what the main Excel file's two sheets were.
    //
    // `boards` is "Hardware & Board": the drop-down lists, top to bottom - each board by its id
    // (its folders, "Commodore/C64/250407"), the names it is listed under and its hardware notes.
    // Its file is found by the id (DataTreeLayout.BoardFilePath), so no path is written here.
    //
    // `oscilloscopes` is "Oscilloscope": one entry per series or model, with every SCPI command
    // the sheet's columns held. The brand is written on every entry - the sheet left it blank
    // under the row that named it, and CRT carried it down when reading.
    //
    // Each sheet's "# Revision date:" line is kept as its own field. Unknown fields are kept and
    // written back, as in BoardDocument.
    // ###########################################################################################
    public sealed class MainDocument
    {
        [JsonPropertyName("formatVersion")] public int FormatVersion { get; set; } = DataTreeLayout.FormatVersion;

        [JsonPropertyName("boardsRevisionDate")] public string BoardsRevisionDate { get; set; } = string.Empty;

        [JsonPropertyName("boards")] public List<BoardListingRow> Boards { get; set; } = new();

        [JsonPropertyName("oscilloscopesRevisionDate")] public string OscilloscopesRevisionDate { get; set; } = string.Empty;

        [JsonPropertyName("oscilloscopes")] public List<OscilloscopeRow> Oscilloscopes { get; set; } = new();

        [JsonExtensionData] public Dictionary<string, JsonElement>? Unknown { get; set; }

        public sealed class BoardListingRow
        {
            [JsonPropertyName("boardId")] public string BoardId { get; set; } = string.Empty;
            [JsonPropertyName("hardwareName")] public string HardwareName { get; set; } = string.Empty;
            [JsonPropertyName("boardName")] public string BoardName { get; set; } = string.Empty;
            [JsonPropertyName("hardwareNotes")] public string HardwareNotes { get; set; } = string.Empty;
            [JsonExtensionData] public Dictionary<string, JsonElement>? Unknown { get; set; }
        }

        // The "Oscilloscope" sheet's columns, in its order (MasterWorkbookSchema names them).
        public sealed class OscilloscopeRow
        {
            [JsonPropertyName("brand")] public string Brand { get; set; } = string.Empty;
            [JsonPropertyName("seriesOrModel")] public string SeriesOrModel { get; set; } = string.Empty;
            [JsonPropertyName("port")] public string Port { get; set; } = string.Empty;
            [JsonPropertyName("debounceTime")] public string DebounceTime { get; set; } = string.Empty;
            [JsonPropertyName("identify")] public string Identify { get; set; } = string.Empty;
            [JsonPropertyName("drainErrorQueue")] public string DrainErrorQueue { get; set; } = string.Empty;
            [JsonPropertyName("operationComplete")] public string OperationComplete { get; set; } = string.Empty;
            [JsonPropertyName("clearStatistics")] public string ClearStatistics { get; set; } = string.Empty;
            [JsonPropertyName("queryActiveTrigger")] public string QueryActiveTrigger { get; set; } = string.Empty;
            [JsonPropertyName("stop")] public string Stop { get; set; } = string.Empty;
            [JsonPropertyName("single")] public string Single { get; set; } = string.Empty;
            [JsonPropertyName("run")] public string Run { get; set; } = string.Empty;
            [JsonPropertyName("queryTriggerMode")] public string QueryTriggerMode { get; set; } = string.Empty;
            [JsonPropertyName("queryTriggerLevel")] public string QueryTriggerLevel { get; set; } = string.Empty;
            [JsonPropertyName("setTriggerLevel")] public string SetTriggerLevel { get; set; } = string.Empty;
            [JsonPropertyName("queryTimeDiv")] public string QueryTimeDiv { get; set; } = string.Empty;
            [JsonPropertyName("setTimeDiv")] public string SetTimeDiv { get; set; } = string.Empty;
            [JsonPropertyName("queryVoltsDiv")] public string QueryVoltsDiv { get; set; } = string.Empty;
            [JsonPropertyName("setVoltsDiv")] public string SetVoltsDiv { get; set; } = string.Empty;
            [JsonPropertyName("dumpImage")] public string DumpImage { get; set; } = string.Empty;
            [JsonPropertyName("timeDivList")] public string TimeDivList { get; set; } = string.Empty;
            [JsonPropertyName("voltsDivList")] public string VoltsDivList { get; set; } = string.Empty;

            // A DEEP CAPTURE OF THE MODEL'S OWN MEMORY (the deep capture plan, 2026-12-01): the way CRT reads its trace and
            // memory (a family CRT knows - Handlers.Oscilloscope.WaveformFamilies), the memory depths it offers with one
            // channel on, the divisions down its screen, its fastest sample rate with one channel on, the most points one
            // read gives, and its command forcing a trigger. Written only when filled - so every model of a main file
            // without them is written as it always was, line for line. The divisions ACROSS its screen and how fast it
            // sends its points are no values of a model since 2026-12-05 ("screenDivisions" and "readSpeed" until then, kept
            // as unknown fields where a file has them): "Test deep capture" measures them on each computer (owner request).
            [JsonPropertyName("waveformReading"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? WaveformReading { get; set; }
            [JsonPropertyName("memoryDepths"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? MemoryDepths { get; set; }
            [JsonPropertyName("screenDivisionsDown"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? ScreenDivisionsDown { get; set; }
            [JsonPropertyName("fastestSampleRate"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? FastestSampleRate { get; set; }
            [JsonPropertyName("pointsPerRead"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? PointsPerRead { get; set; }
            [JsonPropertyName("forceTrigger"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? ForceTrigger { get; set; }

            // WHAT IT TRIGGERS ON, BY ITS OWN COMMANDS (owner request, 2026-12-04: "please populate them in the "Edit my model", so everyone
            // can find it for their scope"; Handlers.Oscilloscope.ScopeTriggerTypes): which edge, the commands setting a rising and a falling
            // edge, which pulse, the widths a pulse is longer or shorter than, the commands setting each of the four pulses, and the pulse
            // trigger's own level. Written only when filled, as the deep capture's.
            [JsonPropertyName("queryTriggerEdge"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryTriggerEdge { get; set; }
            [JsonPropertyName("triggerRisingEdge"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerRisingEdge { get; set; }
            [JsonPropertyName("triggerFallingEdge"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerFallingEdge { get; set; }
            [JsonPropertyName("queryPulseTrigger"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryPulseTrigger { get; set; }
            [JsonPropertyName("queryPulseWidthLonger"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryPulseWidthLonger { get; set; }
            [JsonPropertyName("queryPulseWidthShorter"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryPulseWidthShorter { get; set; }
            [JsonPropertyName("triggerHighPulseLonger"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerHighPulseLonger { get; set; }
            [JsonPropertyName("triggerHighPulseShorter"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerHighPulseShorter { get; set; }
            [JsonPropertyName("triggerLowPulseLonger"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerLowPulseLonger { get; set; }
            [JsonPropertyName("triggerLowPulseShorter"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? TriggerLowPulseShorter { get; set; }
            [JsonPropertyName("queryPulseTriggerLevel"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryPulseTriggerLevel { get; set; }
            [JsonPropertyName("setPulseTriggerLevel"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetPulseTriggerLevel { get; set; }

            // EVERY OTHER COMMAND A DEEP CAPTURE SENDS, A VALUE OF THE MODEL TOO (owner request, 2026-12-04: "do not use any builtin
            // commands. Everything must be available for the user, so we can get their scopes supported for this deep capture"):
            // which channel the trigger looks at; the memory depth, the sample rate and the trigger's sweep; the time offset and
            // channel 1's display, offset and coupling; the waveform reader's channel, mode, format and read range, set to what a deep
            // capture reads and put back as found, its scale and its points; and the frequency counter. Written only when filled.
            [JsonPropertyName("queryEdgeTriggerSource"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryEdgeTriggerSource { get; set; }
            [JsonPropertyName("edgeTriggerOnChannel1"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? EdgeTriggerOnChannel1 { get; set; }
            [JsonPropertyName("queryPulseTriggerSource"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryPulseTriggerSource { get; set; }
            [JsonPropertyName("pulseTriggerOnChannel1"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? PulseTriggerOnChannel1 { get; set; }
            [JsonPropertyName("queryMemoryDepth"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryMemoryDepth { get; set; }
            [JsonPropertyName("setMemoryDepth"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetMemoryDepth { get; set; }
            [JsonPropertyName("querySampleRate"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QuerySampleRate { get; set; }
            [JsonPropertyName("queryTriggerSweep"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryTriggerSweep { get; set; }
            [JsonPropertyName("setTriggerSweep"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetTriggerSweep { get; set; }
            [JsonPropertyName("queryTimeOffset"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryTimeOffset { get; set; }
            [JsonPropertyName("queryChannelShown"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryChannelShown { get; set; }
            [JsonPropertyName("queryChannelOffset"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryChannelOffset { get; set; }
            [JsonPropertyName("setChannelOffset"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetChannelOffset { get; set; }
            [JsonPropertyName("queryChannelCoupling"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryChannelCoupling { get; set; }
            [JsonPropertyName("queryWaveformSource"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformSource { get; set; }
            [JsonPropertyName("setWaveformSource"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetWaveformSource { get; set; }
            [JsonPropertyName("waveformFromChannel1"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? WaveformFromChannel1 { get; set; }
            [JsonPropertyName("queryWaveformMode"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformMode { get; set; }
            [JsonPropertyName("setWaveformMode"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetWaveformMode { get; set; }
            [JsonPropertyName("waveformFromScreen"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? WaveformFromScreen { get; set; }
            [JsonPropertyName("waveformFromMemory"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? WaveformFromMemory { get; set; }
            [JsonPropertyName("queryWaveformFormat"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformFormat { get; set; }
            [JsonPropertyName("setWaveformFormat"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetWaveformFormat { get; set; }
            [JsonPropertyName("waveformAsBytes"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? WaveformAsBytes { get; set; }
            [JsonPropertyName("queryWaveformStart"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformStart { get; set; }
            [JsonPropertyName("setWaveformStart"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetWaveformStart { get; set; }
            [JsonPropertyName("queryWaveformStop"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformStop { get; set; }
            [JsonPropertyName("setWaveformStop"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? SetWaveformStop { get; set; }
            [JsonPropertyName("queryWaveformPreamble"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformPreamble { get; set; }
            [JsonPropertyName("queryWaveformData"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryWaveformData { get; set; }
            [JsonPropertyName("queryCounterSource"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryCounterSource { get; set; }
            [JsonPropertyName("queryCounterValue"), JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? QueryCounterValue { get; set; }

            [JsonExtensionData] public Dictionary<string, JsonElement>? Unknown { get; set; }
        }
    }
}
