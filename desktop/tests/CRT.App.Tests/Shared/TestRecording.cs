using Handlers.DataHandling;

namespace CRT.Data.Tests
{
    // ###########################################################################################
    // Oscilloscope recordings made for the collection tests (OscilloscopeRecording, CollectionRecording): a square wave of 1 kHz at a
    // point a microsecond, two seeds two recordings. Compiled into CRT.Data.Tests and CRT.Server.Tests too, as TestPng is.
    // ###########################################################################################
    public static class TestRecording
    {
        public static OscilloscopeRecordingHeader Header(int points) => new()
        {
            Points = points,
            SecondsPerPoint = 1e-6,
            FirstPointSeconds = -points / 2 * 1e-6,
            VoltsPerCode = 0.04,
            ZeroCode = 100,
            MemoryPoints = points,
            ScreenDivisions = 14,
            SecondsPerDivision = 2e-4,
            VoltsPerDivision = 1,
            ChannelOffset = -2,
            Coupling = "DC",
            TriggerLevel = 1.5,
            TriggerSlope = "POS",
        };

        public static byte[] Codes(int points, int seed = 1) =>
            Enumerable.Range(0, points).Select(i => (byte)((i + points) % 1000 < 500 ? 200 + seed % 8 : 100)).ToArray();

        public static byte[] Of(int points = 20_000, int seed = 1) =>
            OscilloscopeRecording.Write(TestRecording.Header(points), TestRecording.Codes(points, seed));
    }
}
