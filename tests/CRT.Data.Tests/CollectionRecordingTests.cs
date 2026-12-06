using System.Text;
using Handlers.DataHandling;

namespace CRT.Data.Tests
{
    // ###########################################################################################
    // A deep capture's recording in a collection (CollectionRecording): checked to its last byte, as a picture is - a collection is no
    // place to keep anything else.
    // ###########################################################################################
    public sealed class CollectionRecordingTests
    {
        [Fact]
        public void A_recording_CRT_wrote_is_taken() => Assert.Null(CollectionRecording.ProblemOf(TestRecording.Of()));

        [Fact]
        public void Anything_else_is_not()
        {
            foreach (byte[] bytes in new[] { [], TestPng.Rgb(8, 8), Encoding.UTF8.GetBytes("<html>"), TestRecording.Of()[..^1], TestRecording.Of()[..40] })
                Assert.Equal(CollectionRecording.NotARecording, CollectionRecording.ProblemOf(bytes));
        }

        // Bytes after its end, or a field CRT does not write, are somewhere to keep something else.
        [Fact]
        public void A_recording_with_anything_beside_its_points_is_refused()
        {
            byte[] file = TestRecording.Of();
            int length = file[9] | (file[10] << 8);
            string json = Encoding.UTF8.GetString(file, 11, length);

            byte[] With(string head) => [.. file[..9], (byte)Encoding.UTF8.GetByteCount(head), (byte)(Encoding.UTF8.GetByteCount(head) >> 8), .. Encoding.UTF8.GetBytes(head), .. file[(11 + length)..]];

            // Rewritten as it was, it is still a recording: what follows is refused for what it holds.
            Assert.Null(CollectionRecording.ProblemOf(With(json)));
            Assert.Equal(CollectionRecording.NotARecording, CollectionRecording.ProblemOf(With(json[..^1] + ",\"hidden\":\"anything at all\"}")));
            Assert.Equal(CollectionRecording.NotARecording, CollectionRecording.ProblemOf(With("  " + json)));

            // Between its points and their checksum: the points still read, and still are no more than they say.
            byte[] padded = [.. file[..^4], 1, 2, 3, 4, 5, 6, 7, 8, .. file[^4..]];
            Assert.True(OscilloscopeRecording.TryRead(padded, out _, out _, out _));
            Assert.Equal(CollectionRecording.NotARecording, CollectionRecording.ProblemOf(padded));
        }

        // Told by its header, before a point of it is decoded.
        [Fact]
        public void A_recording_of_too_many_points_is_refused()
        {
            byte[] large = TestRecording.Of(CollectionRecording.MaximumPoints + 1);

            Assert.True(large.Length < CollectionRecording.MaximumBytes);
            Assert.Equal(CollectionRecording.TooLarge, CollectionRecording.ProblemOf(large));
            Assert.Equal("A deep capture in a collection is at most 4 million points.", CollectionRecording.TooLarge);
        }
    }
}
