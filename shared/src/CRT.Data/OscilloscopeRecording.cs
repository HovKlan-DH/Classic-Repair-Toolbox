using System;
using System.Buffers.Binary;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // WHAT A RECORDING'S POINTS ARE, said once at its head (OscilloscopeRecording): the moment and the volts of every point,
    // and the oscilloscope's settings it was taken with. Said in seconds and volts - no maker's own references - so another
    // family's recording is the same file: a point's volts are (code - ZeroCode) x VoltsPerCode, its moment
    // FirstPointSeconds + index x SecondsPerPoint, the trigger being 0. A field this CRT does not know is passed over.
    // ###########################################################################################
    public sealed record OscilloscopeRecordingHeader
    {
        [JsonPropertyName("points")] public int Points { get; init; }
        [JsonPropertyName("secondsPerPoint")] public double SecondsPerPoint { get; init; }
        [JsonPropertyName("firstPointSeconds")] public double FirstPointSeconds { get; init; }
        [JsonPropertyName("voltsPerCode")] public double VoltsPerCode { get; init; }
        [JsonPropertyName("zeroCode")] public double ZeroCode { get; init; }

        // The memory it was read from, in points - the recording may be a part of it.
        [JsonPropertyName("memoryPoints")] public long MemoryPoints { get; init; }

        // The screen as it was: divisions across and down - 0 the 8 of most - and what each stood for.
        [JsonPropertyName("screenDivisions")] public int ScreenDivisions { get; init; }

        [JsonPropertyName("screenDivisionsDown")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
        public int ScreenDivisionsDown { get; init; }

        [JsonPropertyName("secondsPerDivision")] public double SecondsPerDivision { get; init; }
        [JsonPropertyName("timeOffset")] public double TimeOffset { get; init; }
        [JsonPropertyName("voltsPerDivision")] public double VoltsPerDivision { get; init; }
        [JsonPropertyName("channelOffset")] public double ChannelOffset { get; init; }
        [JsonPropertyName("coupling")] public string Coupling { get; init; } = string.Empty;

        // Null when it was triggered on nothing with a level.
        [JsonPropertyName("triggerLevel")] public double? TriggerLevel { get; init; }
        [JsonPropertyName("triggerSlope")] public string TriggerSlope { get; init; } = string.Empty;

        // The pulse it triggered on, as PulseTrigger writes one ("high>1E-06") - its slope then the pulse's END, where an oscilloscope
        // triggers - and null for an edge (owner request, 2026-12-04: the trigger type set on the oscilloscope).
        [JsonPropertyName("triggerPulse")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? TriggerPulse { get; init; }

        // What the oscilloscope's own frequency counter said as it was captured - null where it counted nothing.
        [JsonPropertyName("counterHertz")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? CounterHertz { get; init; }
    }

    // ###########################################################################################
    // AN OSCILLOSCOPE RECORDING - a baseline's points themselves, not a picture of them (the deep capture plan, phase 2,
    // 2026-12-02; owner decisions, 2026-12-01: no stored picture for a new capture, "this should be calculated from the data",
    // and a recording is downloaded unless somebody opts out). A baseline names its recording in its "Recording" column, a file
    // of its board as every other ("....crtrec"), its bytes stored under their checksum.
    //
    // THE FILE: the signature, the format's version (a byte), the header's length (two bytes, little-endian), the header as
    // JSON, the points - a byte each, coded - and the CRC-32 of the points as they were (four bytes, little-endian).
    //
    // LOSSLESS, EACH POINT CODED GIVEN THE ONE BEFORE IT AND WHICH OF FOUR IT IS (PointCoder): the owner's DS2202A's points repeat
    // a pattern every four - four converters taking turns, most likely - which one model for all of them smears. Measured
    // 2026-12-02 on its first two real recordings of 1.4 million points, 1.141 MHz on a pin: 248 and 244 KB, where without the
    // four it was 340 and 357 KB, and Brotli's smallest 296 and 292 KB in 3.5 s. (Simulated noise had said otherwise: measure on
    // real recordings before this is changed.)
    //
    // *** WHAT A FILE SAYS IS NEVER TRUSTED ***: it comes from another server. A header is refused unless every number is one a
    // recording can have - at most MaximumPoints, so no file however small can ask for more memory - and TryRead decodes
    // exactly as many points as it says and refuses them when their checksum is another.
    // ###########################################################################################
    public static class OscilloscopeRecording
    {
        public const string Extension = ".crtrec";

        public const int MaximumPoints = 16_000_000;

        // Room for a header of any recording, many times over.
        public const int MaximumHeaderBytes = 4096;

        private const byte FormatVersion = 1;
        private const int ChecksumBytes = 4;

        // As a PNG's: a byte no text has, its name, and a line end a text conversion would change.
        private static readonly byte[] Signature = [0x89, (byte)'C', (byte)'R', (byte)'T', (byte)'R', (byte)'E', (byte)'C', 0x0A];

        private static readonly int FixedBytes = OscilloscopeRecording.Signature.Length + 1 + 2;

        // How many opening bytes TryReadHeader needs.
        public static int BytesNeeded => OscilloscopeRecording.FixedBytes + OscilloscopeRecording.MaximumHeaderBytes;

        // Whether a board's file name - or a path - names a recording.
        public static bool IsRecording(string? path) =>
            string.Equals(Path.GetExtension(path?.Trim() ?? string.Empty), OscilloscopeRecording.Extension, StringComparison.OrdinalIgnoreCase);

        // Whether a file begins as a recording does - whatever the rest of it is.
        public static bool BeginsAsOne(ReadOnlySpan<byte> bytes) => bytes.StartsWith(OscilloscopeRecording.Signature);

        // ###########################################################################################
        // The recording's bytes - of a header that says what `codes` are; anything else is the caller's mistake.
        // ###########################################################################################
        public static byte[] Write(OscilloscopeRecordingHeader header, ReadOnlySpan<byte> codes)
        {
            ArgumentNullException.ThrowIfNull(header);

            if (header.Points != codes.Length || OscilloscopeRecording.ProblemOf(header) is not null)
            {
                throw new ArgumentException(
                    OscilloscopeRecording.ProblemOf(header) ?? $"The header says {header.Points} points of {codes.Length}.", nameof(header));
            }

            byte[] head = JsonSerializer.SerializeToUtf8Bytes(header);

            if (head.Length > OscilloscopeRecording.MaximumHeaderBytes)
                throw new ArgumentException("The header is too long.", nameof(header));

            byte[] coded = PointCoder.Encode(codes);
            var file = new byte[OscilloscopeRecording.FixedBytes + head.Length + coded.Length + OscilloscopeRecording.ChecksumBytes];

            OscilloscopeRecording.Signature.CopyTo(file, 0);
            file[OscilloscopeRecording.Signature.Length] = OscilloscopeRecording.FormatVersion;
            BinaryPrimitives.WriteUInt16LittleEndian(file.AsSpan(OscilloscopeRecording.Signature.Length + 1), (ushort)head.Length);
            head.CopyTo(file, OscilloscopeRecording.FixedBytes);
            coded.CopyTo(file, OscilloscopeRecording.FixedBytes + head.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(file.Length - OscilloscopeRecording.ChecksumBytes), CollectionPng.Crc32(codes));

            return file;
        }

        // ###########################################################################################
        // What the recording is, from its opening bytes (BytesNeeded of them, or the whole file when shorter) - or why it is
        // none. The server's check of an upload (SubmissionContentRules), and the first half of reading one.
        // ###########################################################################################
        public static bool TryReadHeader(ReadOnlySpan<byte> head, out OscilloscopeRecordingHeader header, out string reason) =>
            OscilloscopeRecording.TryReadHeader(head, out header, out _, out reason);

        // ###########################################################################################
        // The recording's header and points - or why it cannot be read. Never throws for what a file holds.
        // ###########################################################################################
        public static bool TryRead(ReadOnlySpan<byte> file, out OscilloscopeRecordingHeader header, out byte[] codes, out string reason)
        {
            codes = [];

            if (!OscilloscopeRecording.TryReadHeader(file, out header, out int pointsAt, out reason))
                return false;

            if (file.Length < pointsAt + OscilloscopeRecording.ChecksumBytes)
            {
                reason = "It ends before its points.";
                return false;
            }

            byte[] read = PointCoder.Decode(file[pointsAt..^OscilloscopeRecording.ChecksumBytes], header.Points);

            if (CollectionPng.Crc32(read) != BinaryPrimitives.ReadUInt32LittleEndian(file[^OscilloscopeRecording.ChecksumBytes..]))
            {
                reason = "Its points are not as they were recorded.";
                return false;
            }

            codes = read;
            return true;
        }

        private static bool TryReadHeader(ReadOnlySpan<byte> head, out OscilloscopeRecordingHeader header, out int pointsAt, out string reason)
        {
            header = new OscilloscopeRecordingHeader();
            pointsAt = 0;

            if (head.Length < OscilloscopeRecording.FixedBytes || !head.StartsWith(OscilloscopeRecording.Signature))
            {
                reason = "It is not an oscilloscope recording.";
                return false;
            }

            if (head[OscilloscopeRecording.Signature.Length] != OscilloscopeRecording.FormatVersion)
            {
                reason = "It is an oscilloscope recording of a newer kind than this CRT can read.";
                return false;
            }

            int length = BinaryPrimitives.ReadUInt16LittleEndian(head[(OscilloscopeRecording.Signature.Length + 1)..]);

            if (length > OscilloscopeRecording.MaximumHeaderBytes || head.Length < OscilloscopeRecording.FixedBytes + length)
            {
                reason = "Its description is not whole.";
                return false;
            }

            OscilloscopeRecordingHeader? read;

            try
            {
                read = JsonSerializer.Deserialize<OscilloscopeRecordingHeader>(head.Slice(OscilloscopeRecording.FixedBytes, length));
            }
            catch (JsonException)
            {
                read = null;
            }

            reason = read is null ? "Its description cannot be read." : OscilloscopeRecording.ProblemOf(read) ?? string.Empty;

            if (read is null || reason.Length > 0)
                return false;

            header = read;
            pointsAt = OscilloscopeRecording.FixedBytes + length;
            return true;
        }

        // What is wrong with a header's numbers or words - null for a recording's.
        private static string? ProblemOf(OscilloscopeRecordingHeader header)
        {
            if (header.Points is < 1 or > OscilloscopeRecording.MaximumPoints || header.MemoryPoints < header.Points)
                return "It says a number of points no recording has.";

            double[] numbers =
            [
                header.SecondsPerPoint, header.FirstPointSeconds, header.VoltsPerCode, header.ZeroCode, header.SecondsPerDivision,
                header.TimeOffset, header.VoltsPerDivision, header.ChannelOffset, header.TriggerLevel ?? 0, header.CounterHertz ?? 0
            ];

            if (!numbers.All(double.IsFinite) ||
                header.SecondsPerPoint <= 0 || header.VoltsPerCode <= 0 || header.SecondsPerDivision <= 0 || header.VoltsPerDivision <= 0 ||
                header.ScreenDivisions is < 4 or > 30 || header.ScreenDivisionsDown is not 0 and (< 4 or > 30) || header.CounterHertz < 0)
            {
                return "It says a scale no recording has.";
            }

            return OscilloscopeRecording.IsWord(header.Coupling) && OscilloscopeRecording.IsWord(header.TriggerSlope) &&
                   (header.TriggerPulse is null || PulseTrigger.TryRead(header.TriggerPulse)?.ToText() == header.TriggerPulse)
                ? null
                : "It says a setting no oscilloscope has.";
        }

        // An oscilloscope's own short word ("DC", "POS"), or none.
        private static bool IsWord(string? word) => word is { Length: <= 16 } && word.All(char.IsAsciiLetterOrDigit);

        // ###########################################################################################
        // THE CODER: an adaptive binary range coder (LZMA's), each point's eight bits coded high bit first in a tree of their
        // own for every value the point before can have and each of the four a point can be - a trace holds one level for long
        // and steps in the same ways, and its noise is what is left to code. Integers alone, so every machine writes and reads the same bytes. Decode makes exactly
        // `count` points whatever the bytes are, reading zeros past their end: wrong bytes are wrong points, told by the checksum.
        // ###########################################################################################
        private static class PointCoder
        {
            private const int Values = 256;
            private const int Phases = 4;
            private const int ProbabilityBits = 15;
            private const int AdaptShift = 4;
            private const uint LeastRange = 0x01000000;

            private static ushort[] EvenOdds()
            {
                var odds = new ushort[Phases * Values * Values];
                Array.Fill(odds, (ushort)(1 << (ProbabilityBits - 1)));
                return odds;
            }

            // Where the tree of point `i` begins, the point before it `before`.
            private static int TreeOf(int i, byte before) => (((i % Phases) * Values) + before) * Values;

            public static byte[] Encode(ReadOnlySpan<byte> codes)
            {
                ushort[] odds = PointCoder.EvenOdds();
                using var output = new MemoryStream(codes.Length / 4);
                ulong low = 0;
                uint range = uint.MaxValue;
                byte held = 0;
                long heldCount = 1;

                void ShiftLow()
                {
                    if ((uint)low < 0xFF000000u || (low >> 32) != 0)
                    {
                        byte carry = (byte)(low >> 32);

                        do
                        {
                            output.WriteByte((byte)(held + carry));
                            held = 0xFF;
                        }
                        while (--heldCount != 0);

                        held = (byte)(low >> 24);
                    }

                    heldCount++;
                    low = (low & 0x00FFFFFF) << 8;
                }

                byte before = 0;

                for (int i = 0; i < codes.Length; i++)
                {
                    byte code = codes[i];
                    int tree = PointCoder.TreeOf(i, before);
                    int node = 1;

                    for (int at = 7; at >= 0; at--)
                    {
                        int bit = (code >> at) & 1;
                        ref ushort odd = ref odds[tree + node];
                        uint bound = (range >> ProbabilityBits) * odd;

                        if (bit == 0)
                        {
                            range = bound;
                            odd += (ushort)(((1 << ProbabilityBits) - odd) >> AdaptShift);
                        }
                        else
                        {
                            low += bound;
                            range -= bound;
                            odd -= (ushort)(odd >> AdaptShift);
                        }

                        while (range < LeastRange)
                        {
                            range <<= 8;
                            ShiftLow();
                        }

                        node = (node << 1) | bit;
                    }

                    before = code;
                }

                for (int i = 0; i < 5; i++)
                    ShiftLow();

                return output.ToArray();
            }

            public static byte[] Decode(ReadOnlySpan<byte> coded, int count)
            {
                ushort[] odds = PointCoder.EvenOdds();
                var codes = new byte[count];

                // The encoder's first byte is always 0.
                int at = 1;
                uint value = 0;
                uint range = uint.MaxValue;

                for (int i = 0; i < 4; i++)
                {
                    value = (value << 8) | (at < coded.Length ? coded[at] : (byte)0);
                    at++;
                }

                byte before = 0;

                for (int i = 0; i < count; i++)
                {
                    int tree = PointCoder.TreeOf(i, before);
                    int node = 1;

                    for (int step = 0; step < 8; step++)
                    {
                        ref ushort odd = ref odds[tree + node];
                        uint bound = (range >> ProbabilityBits) * odd;
                        int bit;

                        if (value < bound)
                        {
                            range = bound;
                            odd += (ushort)(((1 << ProbabilityBits) - odd) >> AdaptShift);
                            bit = 0;
                        }
                        else
                        {
                            value -= bound;
                            range -= bound;
                            odd -= (ushort)(odd >> AdaptShift);
                            bit = 1;
                        }

                        while (range < LeastRange)
                        {
                            range <<= 8;
                            value = (value << 8) | (at < coded.Length ? coded[at] : (byte)0);
                            at++;
                        }

                        node = (node << 1) | bit;
                    }

                    before = codes[i] = (byte)node;
                }

                return codes;
            }
        }
    }
}
