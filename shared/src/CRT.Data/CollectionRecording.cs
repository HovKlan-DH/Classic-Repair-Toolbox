using System;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // A DEEP CAPTURE IN A COLLECTION (owner request, 2026-12-03: "extend this also to the "oscilloscope collections", so please give the
    // user a possibility to do an image capture or a "deep capture""; server 21.1.0): its picture, as every capture has (CollectionPng),
    // and its recording (OscilloscopeRecording), which the page replays.
    //
    // CHECKED TO ITS LAST BYTE, as a picture is, so that a collection is no place to keep anything else: a recording of no more points than
    // MaximumPoints that, written again, is the very bytes sent - nothing beside its points, no field CRT does not write. CRT checks it as it
    // goes into a collection (CollectionStore) and the server as it takes it.
    // ###########################################################################################
    public static class CollectionRecording
    {
        public const string ContentType = "application/octet-stream";

        // A pin's deep capture is 1.4 million points and some 240 KB (CRT reads the memory that takes 12 seconds or less) - room for
        // a faster oscilloscope's, and for noise no coding makes smaller.
        public const int MaximumPoints = 4_000_000;

        public const int MaximumBytes = 4 * 1024 * 1024;

        public const string NotARecording = "This is not an oscilloscope recording.";

        public static string TooLarge => $"A deep capture in a collection is at most {CollectionRecording.MaximumPoints / 1_000_000} million points.";

        // Why `bytes` are no recording a collection takes - null when they are one.
        public static string? ProblemOf(ReadOnlySpan<byte> bytes)
        {
            if (!OscilloscopeRecording.TryReadHeader(bytes, out OscilloscopeRecordingHeader header, out _))
                return CollectionRecording.NotARecording;

            // Before a point of it is decoded: the header says how much memory and time that takes.
            if (bytes.Length > CollectionRecording.MaximumBytes || header.Points > CollectionRecording.MaximumPoints)
                return CollectionRecording.TooLarge;

            return OscilloscopeRecording.TryRead(bytes, out header, out byte[] codes, out _) &&
                   OscilloscopeRecording.Write(header, codes).AsSpan().SequenceEqual(bytes)
                ? null
                : CollectionRecording.NotARecording;
        }
    }
}
