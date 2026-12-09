using System;
using System.Collections.Generic;
using System.IO;
using Handlers.DataHandling;
using Handlers.Geometry;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A DEEP CAPTURE'S SCREEN AS DATA (owner requests, 2026-12-08: "make the data used for the baseline image as a hard requirement to
    // download? Then it will always have at least a static image and how the graph/measurement looks like ... it should not be possible to
    // change T/DIV etc. in this case, as it does not have more data to show", then "one JSON file per board for these deep captures without
    // the full data"; CRT.Data's RecordingScreen holds the file), both ways:
    //
    //   - MADE (Make) from the recording and the view its baseline's picture is drawn by - the trace in each of RecordingScreen.Columns
    //     columns, and what it reads under a replay's screen, worked out as the replay works them out (ScopeReplayPlayer.Show): the points on
    //     the screen measured, the frequency and the duty cycle the whole recording's where it is no steady level;
    //   - READ BACK (Of, Find) as a capture of its own - two points a column, at a quarter and three quarters of it, the least and the most
    //     in the order the trace runs - with the view that draws exactly that screen again: so a recording's picture (RecordingStill) and the
    //     locked screen of the component info window draw it as they draw a recording, and nothing of the drawing is written twice.
    //
    // The board's file is read once while it stays as it was (ReadFile - the last few kept). Every method may run off the UI thread.
    // ###########################################################################################
    public static class RecordingScreens
    {
        // The readings measure at most this many of the points on the screen - every so many of more - as a replay's do.
        private const long MostPointsMeasured = 200_000;

        // How a screen read back says it was triggered.
        private const string TriggerSource = "CHAN1";

        // The boards' files read last - going between two boards' popups reads neither again.
        private const int FilesKept = 4;

        private static readonly System.Threading.Lock FilesGate = new();
        private static readonly List<(string Path, long Length, long Written, IReadOnlyList<RecordingScreenEntry> Entries)> FilesRead = [];

        // ###########################################################################################
        // THE SCREEN READ BACK: a capture standing for it (Trace), the view that draws it as it was (View - a baseline's "Thumbnail view"
        // text, RecordingView) and what it read (Measured - null for nothing measured).
        // ###########################################################################################
        public sealed record Read(DeepTrace Trace, string View, TraceMeasurements? Measured);

        // ###########################################################################################
        // The entry of the recording the board names `recording` - `trace` - as its baseline's picture shows it, by `thumbnailView` ("" as
        // captured).
        // ###########################################################################################
        public static RecordingScreenEntry Make(DeepTrace trace, string recording, string? thumbnailView, int columns = RecordingScreen.Columns)
        {
            ArgumentNullException.ThrowIfNull(trace);

            (ReplayView view, double moment) = ReplayView.OfPicture(trace, thumbnailView);
            int across = Math.Max(1, trace.ScreenDivisions);
            double half = view.SecondsPerDivision * across / 2;
            double middle = moment + view.TimeOffset;

            (byte[] least, byte[] most) = RecordingScreen.ColumnsOf(
                trace.Codes, trace.SecondsAt(0), trace.Preamble.XIncrement, middle - half, 2 * half / columns, columns);

            TraceMeasurements? measured = trace.MeasureBetween(trace.IndexAt(middle - half), trace.IndexAt(middle + half) + 1, MostPointsMeasured);

            if (measured is { IsSteady: false })
            {
                var replay = new DeepReplay(trace);
                measured = replay.Frequency is double hertz ? measured with { Frequency = hertz } : measured;
                measured = replay.Duty is double duty ? measured with { Duty = duty } : measured;
            }

            WaveformPreamble preamble = trace.Preamble;

            return RecordingScreen.Entry(
                recording,
                thumbnailView,
                new RecordingScreenHeader
                {
                    Columns = columns,
                    ScreenDivisions = across,
                    ScreenDivisionsDown = trace.DivisionsDown == VirtualScopeGeometry.VerticalDivisions ? 0 : trace.DivisionsDown,
                    SecondsPerDivision = view.SecondsPerDivision,
                    TimeOffset = view.TimeOffset,
                    VoltsPerDivision = view.VoltsPerDivision,
                    ZeroVolts = view.OffsetFor(trace.Channel),
                    TriggerLevel = view.TriggerLevel,
                    TriggerSlope = view.TriggerSlope,
                    TriggerPulse = view.Pulse?.ToText(),
                    VoltsPerCode = preamble.YIncrement,
                    ZeroCode = preamble.YOrigin + preamble.YReference,
                    Measured = measured is not null,
                    Maximum = measured?.Maximum ?? 0,
                    Minimum = measured?.Minimum ?? 0,
                    Average = measured?.Average ?? 0,
                    Top = measured?.Top ?? 0,
                    Base = measured?.Base ?? 0,
                    Frequency = measured?.Frequency,
                    Duty = measured?.Duty,
                },
                least,
                most);
        }

        // ###########################################################################################
        // The screen an entry holds - null, and why, for one that is none, or a screen the trace never reaches.
        // ###########################################################################################
        public static Read? Of(RecordingScreenEntry entry, out string reason)
        {
            ArgumentNullException.ThrowIfNull(entry);

            if (!RecordingScreen.TryUnpack(entry, out byte[] least, out byte[] most, out reason))
            {
                return null;
            }

            RecordingScreenHeader header = entry.Screen;
            int first = 0;
            int last = least.Length - 1;

            while (first <= last && least[first] > most[first])
            {
                first++;
            }

            while (last >= first && least[last] > most[last])
            {
                last--;
            }

            if (first > last)
            {
                reason = "The trace never reaches its screen.";
                return null;
            }

            // Two points a column, the way the trace runs: from the end nearer the column before.
            var codes = new byte[(last - first + 1) * 2];
            double before = (least[first] + most[first]) / 2.0;

            for (int column = first; column <= last; column++)
            {
                byte low = least[column] <= most[column] ? least[column] : (byte)Math.Round(before);
                byte high = least[column] <= most[column] ? most[column] : low;
                bool falls = before > (low + high) / 2.0;
                int at = (column - first) * 2;

                codes[at] = falls ? high : low;
                codes[at + 1] = falls ? low : high;
                before = codes[at + 1];
            }

            int across = header.ScreenDivisions;
            double perColumn = header.SecondsPerDivision * across / header.Columns;
            double left = header.TimeOffset - (header.SecondsPerDivision * across / 2);
            var preamble = new WaveformPreamble(codes.Length, perColumn / 2, left + ((first + 0.25) * perColumn), 0, header.VoltsPerCode, header.ZeroCode, 0);
            var channel = new VirtualScopeChannelSettings(1, header.VoltsPerDivision, header.ZeroVolts, string.Empty, preamble);
            PulseTrigger? pulse = PulseTrigger.TryRead(header.TriggerPulse);
            var settings = new VirtualScopeSettings(
                header.SecondsPerDivision,
                0,
                2 / perColumn,
                pulse is null ? "EDGE" : "PULS",
                TriggerSource,
                header.TriggerLevel,
                header.TriggerSlope,
                string.Empty,
                [channel],
                null,
                header.ScreenDivisionsDown == 0 ? VirtualScopeGeometry.VerticalDivisions : header.ScreenDivisionsDown,
                pulse);

            var trace = new DeepTrace(codes, preamble, settings, channel, codes.Length, across);
            string view = new RecordingView(
                header.SecondsPerDivision, header.VoltsPerDivision, header.TriggerLevel, 0, 0, Pulse: pulse, TimeOffset: header.TimeOffset).ToText();
            TraceMeasurements? measured = header.Measured
                ? new TraceMeasurements(header.Maximum, header.Minimum, header.Average, header.Top, header.Base, header.Frequency, header.Duty)
                : null;

            return new Read(trace, view, measured);
        }

        // ###########################################################################################
        // The screen of `recording` by `view` in the board's file at `path` - null, and why, for none there.
        // ###########################################################################################
        public static Read? Find(string? path, string? recording, string? view, out string reason)
        {
            if (RecordingScreens.ReadFile(path, out reason) is not { } entries)
            {
                return null;
            }

            if (RecordingScreen.Find(entries, recording, view) is not { } entry)
            {
                reason = $"The board's deep capture screens hold none of [{recording}] as its picture shows it.";
                return null;
            }

            return RecordingScreens.Of(entry, out reason);
        }

        // Whether the board's file at `path` holds the screen of `recording` by `view`.
        public static bool Holds(string? path, string? recording, string? view) =>
            RecordingScreens.ReadFile(path, out _) is { } entries && RecordingScreen.Find(entries, recording, view) is not null;

        // ###########################################################################################
        // The board's file of screens at `path` - read again only once it is another file there (its length or time written moved) -
        // opened so that it can be deleted meanwhile, as a recording is (RecordingTrace.ReadFile); null for a file that is none, or
        // cannot be read.
        // ###########################################################################################
        public static IReadOnlyList<RecordingScreenEntry>? ReadFile(string? path, out string reason)
        {
            reason = "There are no deep capture screens.";

            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                var info = new FileInfo(path);
                long written = info.LastWriteTimeUtc.Ticks;

                lock (RecordingScreens.FilesGate)
                {
                    int at = RecordingScreens.FilesRead.FindIndex(read =>
                        string.Equals(read.Path, path, StringComparison.OrdinalIgnoreCase) && read.Length == info.Length && read.Written == written);

                    if (at >= 0)
                    {
                        reason = string.Empty;
                        return RecordingScreens.FilesRead[at].Entries;
                    }
                }

                if (info.Length > RecordingScreen.MaximumBytes)
                {
                    reason = "It is larger than any file of deep capture screens.";
                    return null;
                }

                byte[] bytes;

                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                {
                    bytes = new byte[stream.Length];
                    stream.ReadExactly(bytes);
                }

                if (!RecordingScreen.TryRead(bytes, out IReadOnlyList<RecordingScreenEntry> entries, out reason))
                {
                    return null;
                }

                // Kept only by a stamp that tells files apart (code review loop, 2026-12-09): a settled one (two writes of one length
                // inside a clock tick share a stamp - StampSettling), still the file's after the read - a write meanwhile would have
                // been kept under the stamp before it.
                var after = new FileInfo(path);

                if (!Handlers.DataHandling.StampSettling.IsSettled(info.LastWriteTimeUtc) ||
                    after.Length != bytes.Length || after.LastWriteTimeUtc.Ticks != written)
                {
                    return entries;
                }

                lock (RecordingScreens.FilesGate)
                {
                    RecordingScreens.FilesRead.RemoveAll(read => string.Equals(read.Path, path, StringComparison.OrdinalIgnoreCase));
                    RecordingScreens.FilesRead.Add((path, bytes.Length, written, entries));

                    while (RecordingScreens.FilesRead.Count > RecordingScreens.FilesKept)
                    {
                        RecordingScreens.FilesRead.RemoveAt(0);
                    }
                }

                return entries;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                reason = ex.Message;
                return null;
            }
        }
    }
}
