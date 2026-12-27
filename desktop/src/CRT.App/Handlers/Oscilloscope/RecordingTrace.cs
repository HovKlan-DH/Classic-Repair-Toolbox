using System;
using System.IO;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A DEEP CAPTURE AS THE FILE A BASELINE KEEPS OF IT, AND BACK (the deep capture plan, phase 3, 2026-12-02): CRT.Data's
    // OscilloscopeRecording holds the points and what they are read by; DeepTrace is what CRT draws and replays. Both ways are
    // here, so what is replayed from a file is what was captured.
    // ###########################################################################################
    public static class RecordingTrace
    {
        // Channel 1's, as CRT captures no other - what a trace read from a file says it was triggered by.
        private const string TriggerSource = "CHAN1";
        private const string TriggerMode = "EDGE";
        private const string PulseMode = "PULS";

        public static byte[] Write(DeepTrace trace)
        {
            ArgumentNullException.ThrowIfNull(trace);

            WaveformPreamble preamble = trace.Preamble;
            return OscilloscopeRecording.Write(
                new OscilloscopeRecordingHeader
                {
                    Points = trace.Count,
                    SecondsPerPoint = preamble.XIncrement,
                    FirstPointSeconds = trace.SecondsAt(0),
                    VoltsPerCode = preamble.YIncrement,
                    ZeroCode = preamble.YOrigin + preamble.YReference,
                    MemoryPoints = trace.MemoryPoints,
                    ScreenDivisions = trace.ScreenDivisions,
                    ScreenDivisionsDown = trace.DivisionsDown == Geometry.VirtualScopeGeometry.VerticalDivisions ? 0 : trace.DivisionsDown,
                    SecondsPerDivision = trace.Settings.SecondsPerDivision,
                    TimeOffset = trace.Settings.TimeOffset,
                    VoltsPerDivision = trace.Channel.VoltsPerDivision,
                    ChannelOffset = trace.Channel.Offset,
                    Coupling = trace.Channel.Coupling,
                    TriggerLevel = trace.Settings.TriggerLevel,
                    TriggerSlope = trace.Settings.TriggerSlope,
                    TriggerPulse = trace.Settings.Pulse?.ToText(),
                    CounterHertz = trace.Settings.CounterHertz,
                },
                trace.Codes);
        }

        // The capture a recording's bytes hold - null, and why, for bytes that are none.
        public static DeepTrace? Read(ReadOnlySpan<byte> file, out string reason)
        {
            if (!OscilloscopeRecording.TryRead(file, out OscilloscopeRecordingHeader header, out byte[] codes, out reason))
            {
                return null;
            }

            var preamble = new WaveformPreamble(
                header.Points, header.SecondsPerPoint, header.FirstPointSeconds, 0, header.VoltsPerCode, header.ZeroCode, 0);
            var channel = new VirtualScopeChannelSettings(1, header.VoltsPerDivision, header.ChannelOffset, header.Coupling, preamble);
            PulseTrigger? pulse = PulseTrigger.TryRead(header.TriggerPulse);
            var settings = new VirtualScopeSettings(
                header.SecondsPerDivision,
                header.TimeOffset,
                1 / header.SecondsPerPoint,
                pulse is null ? TriggerMode : PulseMode,
                TriggerSource,
                header.TriggerLevel,
                header.TriggerSlope,
                string.Empty,
                [channel],
                header.CounterHertz,
                header.ScreenDivisionsDown == 0 ? Geometry.VirtualScopeGeometry.VerticalDivisions : header.ScreenDivisionsDown,
                pulse);

            return new DeepTrace(codes, preamble, settings, channel, header.MemoryPoints, header.ScreenDivisions);
        }

        // ###########################################################################################
        // The capture in the recording at `path` - opened so that it can be deleted meanwhile (WorklogPhotoViewerWindow's Decode says
        // why); null for a file that is none, or cannot be read.
        // ###########################################################################################
        public static DeepTrace? ReadFile(string? path, out string reason)
        {
            reason = "There is no recording.";

            if (string.IsNullOrWhiteSpace(path) || !OscilloscopeRecording.IsRecording(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                var bytes = new byte[stream.Length];
                stream.ReadExactly(bytes);
                return RecordingTrace.Read(bytes, out reason);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                reason = ex.Message;
                return null;
            }
        }
    }
}
