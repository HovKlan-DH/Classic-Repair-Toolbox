using System;
using System.Buffers.Text;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // WHAT A RECORDING'S SCREEN SHOWS, said in its entry (RecordingScreenEntry.Screen): the oscilloscope's settings the screen is drawn
    // by - its view of the recording - where 0 V stands, what a code is in volts, and what the trace on it measures. Said in seconds and
    // volts, as a recording's own head (OscilloscopeRecordingHeader). A field this CRT does not know is passed over.
    // ###########################################################################################
    public sealed record RecordingScreenHeader
    {
        [JsonPropertyName("columns")] public int Columns { get; init; }

        // The screen: divisions across and down - 0 the 8 of most - and what each stands for.
        [JsonPropertyName("screenDivisions")] public int ScreenDivisions { get; init; }

        [JsonPropertyName("screenDivisionsDown")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
        public int ScreenDivisionsDown { get; init; }

        [JsonPropertyName("secondsPerDivision")] public double SecondsPerDivision { get; init; }

        // Where the trigger stands from the screen's middle (ReplayView.TimeOffset) - later is right of it.
        [JsonPropertyName("timeOffset")] public double TimeOffset { get; init; }
        [JsonPropertyName("voltsPerDivision")] public double VoltsPerDivision { get; init; }

        // The "0V position": the volts the screen's middle line stands below 0 V by, as the channel's offset is said.
        [JsonPropertyName("zeroVolts")] public double ZeroVolts { get; init; }

        // Null when it triggers on nothing with a level.
        [JsonPropertyName("triggerLevel")] public double? TriggerLevel { get; init; }
        [JsonPropertyName("triggerSlope")] public string TriggerSlope { get; init; } = string.Empty;

        // The pulse it triggers on, as PulseTrigger writes one - null for an edge.
        [JsonPropertyName("triggerPulse")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? TriggerPulse { get; init; }

        // A code's volts: (code - ZeroCode) x VoltsPerCode, as in its recording.
        [JsonPropertyName("voltsPerCode")] public double VoltsPerCode { get; init; }
        [JsonPropertyName("zeroCode")] public double ZeroCode { get; init; }

        // ###########################################################################################
        // WHAT THE TRACE ON IT MEASURES - the readings under a replay's screen, as CRT worked them out from the whole recording: its
        // most, least and average volts, the levels it sits at (95th and 5th percentile), and the recording's frequency and duty cycle
        // where it is a clock. Measured false: nothing measured (fewer than two points on the screen).
        // ###########################################################################################
        [JsonPropertyName("measured")] public bool Measured { get; init; }
        [JsonPropertyName("maximum")] public double Maximum { get; init; }
        [JsonPropertyName("minimum")] public double Minimum { get; init; }
        [JsonPropertyName("average")] public double Average { get; init; }
        [JsonPropertyName("top")] public double Top { get; init; }
        [JsonPropertyName("base")] public double Base { get; init; }

        [JsonPropertyName("frequency")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? Frequency { get; init; }

        [JsonPropertyName("duty")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? Duty { get; init; }
    }

    // ###########################################################################################
    // ONE DEEP CAPTURE'S SCREEN in the board's file (RecordingScreen): of the recording `Recording` (the board's name for it) as the
    // view `View` (a baseline's "Thumbnail view" text, "" as captured) shows it - its settings and readings readable (Screen), and where
    // the trace runs in each of Screen.Columns columns packed into one line of text (Trace: the least and the most code of each column,
    // in turn, Deflate-packed and written as base64url).
    // ###########################################################################################
    public sealed record RecordingScreenEntry
    {
        [JsonPropertyName("recording")] public string Recording { get; init; } = string.Empty;
        [JsonPropertyName("view")] public string View { get; init; } = string.Empty;
        [JsonPropertyName("screen")] public RecordingScreenHeader Screen { get; init; } = new();
        [JsonPropertyName("trace")] public string Trace { get; init; } = string.Empty;
    }

    // ###########################################################################################
    // THE DEEP CAPTURES' SCREENS OF A BOARD - ONE JSON FILE FOR ALL OF THEM (owner requests, 2026-12-08: "make the data used for the
    // baseline image as a hard requirement to download? Then it will always have at least a static image and how the graph/measurement
    // looks like", then "one JSON file per board for these deep captures without the full data"): each deep capture's screen as its
    // baseline's picture shows it - some 3 KB a capture, where its recording is 200-350 KB (measured on the owner's 40 captures of the C64
    // 250425: 6.6 MB of recordings) - in ONE file of the board, FileName, which the data manifest lists as every board file (a recording
    // it does not - RecordingDownloads), so everybody downloads it with the board, in ONE request: a deep capture whose recording is not
    // on this computer is still shown, as it looks, its controls locked. (A file per capture came first, the same day: forty small
    // downloads and forty files to clean up for a board's forty captures.)
    //
    // A baseline whose capture has an entry names the file in its "Recording screen" column - which keeps the file with the board as
    // every file a row names is kept - and its entry is found by its recording and view (Find). An entry no row asks for is passed over,
    // and goes the next time the file is made. The column is MADE, never a change of its own ([NoChangeOfItsOwn]). CRT makes the file
    // before a submission is sent (CRT.App's RecordingScreens, TabDrafts.MakeRecordingScreensAsync), carrying over the entries of
    // captures whose recordings are not on that computer. That an entry's trace is a picture of its recording is not checked at the
    // server, which reads no recording - what a contributor's CRT made is taken.
    //
    // *** WHAT A FILE SAYS IS NEVER TRUSTED ***: it comes from another server. TryRead refuses a file larger than MaximumBytes, more than
    // MaximumEntries entries, two of one recording and view, and an entry whose numbers no screen has or whose trace does not unpack to
    // exactly its columns - so no file, however small, asks for much memory.
    // ###########################################################################################
    public static class RecordingScreen
    {
        // The board's name for the file - beside the baselines it is of. A row naming any other is an error (BoardDataChecks).
        public const string FileName = "Scope baseline/Deep capture screens.json";

        // How many columns CRT makes - as wide as a large component info window draws it, pixel for pixel.
        public const int Columns = 1600;

        public const int MaximumColumns = 4096;

        public const int MaximumEntries = 2000;

        // Some 3 KB a capture: room for well over a thousand.
        public const int MaximumBytes = 4 * 1024 * 1024;

        // A recording's name and a view's text are keys, never paths - but bounded all the same.
        private const int MaximumNameLength = 400;

        // A trace of MaximumColumns columns packed as badly as Deflate can, written as base64url.
        private const int MaximumTraceLength = 16 * 1024;

        private const int FormatVersion = 1;

        private static readonly JsonSerializerOptions WriteOptions = new()
        {
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            WriteIndented = false,
        };

        // Whether a board's file name is the board's deep capture screens.
        public static bool IsScreensFile(string? name) =>
            string.Equals(BoardFileNames.Normalise(name), RecordingScreen.FileName, StringComparison.OrdinalIgnoreCase);

        // ###########################################################################################
        // Whether a baseline's picture found on this computer is the screens file: a row names no other JSON file (SubmissionFileRules
        // takes no other), and the store keeps each file by its checksum and extension alone, so the path says only that.
        // ###########################################################################################
        public static bool IsScreensFilePath(string? path) =>
            string.Equals(Path.GetExtension(path?.Trim() ?? string.Empty), Path.GetExtension(RecordingScreen.FileName), StringComparison.OrdinalIgnoreCase);

        // What finds an entry: the recording's name as a board compares names, and the view as written.
        public static string KeyOf(string? recording, string? view) =>
            $"{BoardFileNames.Normalise(recording).ToLowerInvariant()}\n{(view ?? string.Empty).Trim()}";

        // The entry of `recording` by `view` - null for none.
        public static RecordingScreenEntry? Find(IEnumerable<RecordingScreenEntry> entries, string? recording, string? view)
        {
            ArgumentNullException.ThrowIfNull(entries);

            if (string.IsNullOrWhiteSpace(recording))
                return null;

            string key = RecordingScreen.KeyOf(recording, view);
            return entries.FirstOrDefault(entry => RecordingScreen.KeyOf(entry.Recording, entry.View) == key);
        }

        // ###########################################################################################
        // WHERE THE TRACE RUNS IN EACH OF `columns` COLUMNS - the ONE rule, CRT's picture of a recording on this computer drawn by it too
        // (RecordingStill): the screen from `leftSeconds`, each column `secondsPerColumn` wide, of the points `codes` - the first at
        // `firstPointSeconds`, one every `secondsPerPoint`. In each column the least and the most of the points inside it and of the line
        // at its two edges, worked out between the points either side (so a steep edge fills every row it crosses, and the line between
        // two points zoomed apart is there too); a column outside the points has none - its least above its most.
        // ###########################################################################################
        public static (byte[] Least, byte[] Most) ColumnsOf(
            ReadOnlySpan<byte> codes, double firstPointSeconds, double secondsPerPoint, double leftSeconds, double secondsPerColumn, int columns)
        {
            var least = new byte[Math.Max(0, columns)];
            var most = new byte[least.Length];

            for (int column = 0; column < least.Length; column++)
            {
                double from = (leftSeconds + (column * secondsPerColumn) - firstPointSeconds) / secondsPerPoint;
                double to = (leftSeconds + ((column + 1) * secondsPerColumn) - firstPointSeconds) / secondsPerPoint;
                double low = double.MaxValue;
                double high = double.MinValue;

                long first = Math.Max(0, (long)Math.Ceiling(from));
                long last = Math.Min(codes.Length, (long)Math.Ceiling(to));

                for (long i = first; i < last; i++)
                {
                    low = Math.Min(low, codes[(int)i]);
                    high = Math.Max(high, codes[(int)i]);
                }

                foreach (double at in new[] { from, to })
                {
                    if (RecordingScreen.CodeAt(codes, at) is double code)
                    {
                        low = Math.Min(low, code);
                        high = Math.Max(high, code);
                    }
                }

                if (low > high)
                {
                    least[column] = byte.MaxValue;
                    most[column] = 0;
                    continue;
                }

                least[column] = (byte)Math.Clamp(Math.Floor(low), 0, 255);
                most[column] = (byte)Math.Clamp(Math.Ceiling(high), 0, 255);
            }

            return (least, most);
        }

        // The line at the fractional point `at`, between the points either side - null outside the points.
        private static double? CodeAt(ReadOnlySpan<byte> codes, double at)
        {
            if (double.IsNaN(at) || codes.Length == 0 || at < 0 || at > codes.Length - 1)
            {
                return null;
            }

            long i = Math.Min((long)Math.Floor(at), codes.Length - 2);

            if (i < 0)
            {
                return codes[0];
            }

            double before = codes[(int)i];
            return before + ((at - i) * (codes[(int)i + 1] - before));
        }

        // ###########################################################################################
        // The entry of `recording` by `view`: `header` says what `least` and `most` are - anything else is the caller's mistake.
        // ###########################################################################################
        public static RecordingScreenEntry Entry(string recording, string? view, RecordingScreenHeader header, ReadOnlySpan<byte> least, ReadOnlySpan<byte> most)
        {
            ArgumentNullException.ThrowIfNull(header);

            if (header.Columns != least.Length || header.Columns != most.Length || RecordingScreen.ProblemOf(header) is not null)
            {
                throw new ArgumentException(
                    RecordingScreen.ProblemOf(header) ?? $"The header says {header.Columns} columns of {least.Length} and {most.Length}.", nameof(header));
            }

            var columns = new byte[header.Columns * 2];

            for (int i = 0; i < header.Columns; i++)
            {
                columns[i * 2] = least[i];
                columns[(i * 2) + 1] = most[i];
            }

            using var packed = new MemoryStream();

            using (var deflate = new DeflateStream(packed, CompressionLevel.SmallestSize, leaveOpen: true))
            {
                deflate.Write(columns);
            }

            var entry = new RecordingScreenEntry
            {
                Recording = BoardFileNames.Normalise(recording),
                View = (view ?? string.Empty).Trim(),
                Screen = header,
                Trace = Base64Url.EncodeToString(packed.ToArray()),
            };

            return RecordingScreen.ProblemOf(entry) is { } problem ? throw new ArgumentException(problem, nameof(recording)) : entry;
        }

        // ###########################################################################################
        // THE FILE'S BYTES - the same entries are always the same bytes: one entry a line, in the order of their recordings and views,
        // "\n", no BOM. Two entries of one recording and view are the caller's mistake.
        // ###########################################################################################
        public static byte[] Write(IEnumerable<RecordingScreenEntry> entries)
        {
            ArgumentNullException.ThrowIfNull(entries);

            List<RecordingScreenEntry> ordered = [.. entries.OrderBy(entry => RecordingScreen.KeyOf(entry.Recording, entry.View), StringComparer.Ordinal)];

            if (ordered.Select(entry => RecordingScreen.KeyOf(entry.Recording, entry.View)).Distinct(StringComparer.Ordinal).Count() != ordered.Count)
                throw new ArgumentException("Two entries are of one recording and view.", nameof(entries));

            var text = new StringBuilder();
            text.Append("{\"formatVersion\":").Append(RecordingScreen.FormatVersion).Append(",\"screens\":[");

            for (int i = 0; i < ordered.Count; i++)
            {
                text.Append(i == 0 ? "\n" : ",\n").Append(JsonSerializer.Serialize(ordered[i], RecordingScreen.WriteOptions));
            }

            text.Append(ordered.Count == 0 ? "]}\n" : "\n]}\n");
            return new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(text.ToString());
        }

        // ###########################################################################################
        // The file's entries - or why it is none. Every entry is checked whole, its trace unpacked; never throws for what a file holds.
        // The server's check of an upload (SubmissionContentRules) and CRT's reading of one alike.
        // ###########################################################################################
        public static bool TryRead(ReadOnlySpan<byte> file, out IReadOnlyList<RecordingScreenEntry> entries, out string reason)
        {
            entries = [];

            if (file.Length > RecordingScreen.MaximumBytes)
            {
                reason = "It is larger than any file of deep capture screens.";
                return false;
            }

            Document? read;

            try
            {
                read = JsonSerializer.Deserialize<Document>(file);
            }
            catch (JsonException)
            {
                read = null;
            }

            if (read?.Screens is null)
            {
                reason = "It is not a file of deep capture screens.";
                return false;
            }

            if (read.FormatVersion != RecordingScreen.FormatVersion)
            {
                reason = "It is a file of deep capture screens of a newer kind than this CRT can read.";
                return false;
            }

            if (read.Screens.Count > RecordingScreen.MaximumEntries)
            {
                reason = $"It holds more than {RecordingScreen.MaximumEntries} deep capture screens.";
                return false;
            }

            var keys = new HashSet<string>(StringComparer.Ordinal);

            foreach (RecordingScreenEntry? entry in read.Screens)
            {
                if (entry is null)
                {
                    reason = "One of its screens is empty.";
                    return false;
                }

                if (RecordingScreen.ProblemOf(entry) is { } problem)
                {
                    reason = problem;
                    return false;
                }

                if (!keys.Add(RecordingScreen.KeyOf(entry.Recording, entry.View)))
                {
                    reason = $"It holds two screens of [{entry.Recording}] by one view.";
                    return false;
                }

                if (!RecordingScreen.TryUnpack(entry, out _, out _, out reason))
                    return false;
            }

            entries = [.. read.Screens.Select(entry => entry!)];
            reason = string.Empty;
            return true;
        }

        // ###########################################################################################
        // An entry's columns - or why they cannot be had: exactly as many as it says, and its trace nothing more.
        // ###########################################################################################
        public static bool TryUnpack(RecordingScreenEntry entry, out byte[] least, out byte[] most, out string reason)
        {
            ArgumentNullException.ThrowIfNull(entry);

            least = [];
            most = [];

            if (RecordingScreen.ProblemOf(entry) is { } problem)
            {
                reason = problem;
                return false;
            }

            byte[] packed;

            try
            {
                packed = Base64Url.DecodeFromChars(entry.Trace);
            }
            catch (FormatException)
            {
                reason = $"The screen of [{entry.Recording}] is not written as a trace.";
                return false;
            }

            var columns = new byte[entry.Screen.Columns * 2];
            bool whole;

            try
            {
                using var deflate = new DeflateStream(new MemoryStream(packed), CompressionMode.Decompress);
                int read = 0;

                while (read < columns.Length && deflate.Read(columns, read, columns.Length - read) is int got and > 0)
                {
                    read += got;
                }

                whole = read == columns.Length && deflate.ReadByte() < 0;
            }
            catch (InvalidDataException)
            {
                whole = false;
            }

            if (!whole)
            {
                reason = $"The trace of [{entry.Recording}] is not as long as its screen says.";
                return false;
            }

            least = new byte[entry.Screen.Columns];
            most = new byte[entry.Screen.Columns];

            for (int i = 0; i < entry.Screen.Columns; i++)
            {
                least[i] = columns[i * 2];
                most[i] = columns[(i * 2) + 1];
            }

            reason = string.Empty;
            return true;
        }

        // What is wrong with an entry - null for one a screen can be.
        private static string? ProblemOf(RecordingScreenEntry entry) =>
            !OscilloscopeRecording.IsRecording(entry.Recording) || entry.Recording.Length > RecordingScreen.MaximumNameLength
                ? $"[{RecordingScreen.Cut(entry.Recording)}] is not the name of an oscilloscope recording."
                : entry.View is null || entry.View.Length > RecordingScreen.MaximumNameLength
                    ? $"The view of [{entry.Recording}] is longer than any."
                    : entry.Screen is null
                        ? $"The screen of [{entry.Recording}] says nothing."
                        : RecordingScreen.ProblemOf(entry.Screen) is { } problem
                            ? $"The screen of [{entry.Recording}]: {problem}"
                            : string.IsNullOrEmpty(entry.Trace) || entry.Trace.Length > RecordingScreen.MaximumTraceLength
                                ? $"The trace of [{entry.Recording}] is missing or longer than any."
                                : null;

        // What is wrong with a header's numbers or words - null for a screen's.
        private static string? ProblemOf(RecordingScreenHeader header)
        {
            if (header.Columns is < 2 or > RecordingScreen.MaximumColumns)
                return "It says a number of columns no screen has.";

            double[] numbers =
            [
                header.SecondsPerDivision, header.TimeOffset, header.VoltsPerDivision, header.ZeroVolts, header.TriggerLevel ?? 0,
                header.VoltsPerCode, header.ZeroCode, header.Maximum, header.Minimum, header.Average, header.Top, header.Base,
                header.Frequency ?? 0, header.Duty ?? 0
            ];

            if (!numbers.All(double.IsFinite) ||
                header.SecondsPerDivision <= 0 || header.VoltsPerDivision <= 0 || header.VoltsPerCode <= 0 ||
                header.ScreenDivisions is < 4 or > 30 || header.ScreenDivisionsDown is not 0 and (< 4 or > 30) ||
                header.Frequency < 0 || header.Duty is < 0 or > 100)
            {
                return "It says a scale no screen has.";
            }

            return header.TriggerSlope is { Length: <= 16 } slope && slope.All(char.IsAsciiLetterOrDigit) &&
                   (header.TriggerPulse is null || PulseTrigger.TryRead(header.TriggerPulse)?.ToText() == header.TriggerPulse)
                ? null
                : "It says a setting no oscilloscope has.";
        }

        // A name said in a reason - never more of it than a line holds.
        private static string Cut(string? name) =>
            name is null ? string.Empty : name.Length <= 80 ? name : name[..80] + "...";

        // The file as read: its version and its entries - any of which may be missing in a file that is none.
        private sealed class Document
        {
            [JsonPropertyName("formatVersion")] public int FormatVersion { get; init; }
            [JsonPropertyName("screens")] public List<RecordingScreenEntry?>? Screens { get; init; }
        }
    }

    // ###########################################################################################
    // A VALUE MADE FROM ITS ROW'S OTHERS, NEVER A CHANGE OF ITS OWN (2026-12-08; a baseline's "Recording screen" - it names the board's
    // deep capture screens when they hold its capture's): BoardDataDiffer.DifferingFields passes it over, and so does the table's cell (its
    // sheet's NoChangeOfItsOwnColumns - BoardWorkbookSchemaTests holds the two together). What it follows changing is the change.
    // ###########################################################################################
    [AttributeUsage(AttributeTargets.Property)]
    public sealed class NoChangeOfItsOwnAttribute : Attribute
    {
    }
}
