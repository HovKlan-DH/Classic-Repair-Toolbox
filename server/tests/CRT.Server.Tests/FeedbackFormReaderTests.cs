using System.IO.Compression;
using System.Net.Http.Headers;
using System.Text;
using CRT.Server.Handlers.Feedback;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // The feedback form as the server reads it - fed the very form CRT builds
    // (FeedbackContract.BuildForm), so a field renamed on one side fails here, and the form older
    // CRTs send, written out by hand with the names they have always used, so the contract cannot
    // drift away from what is already installed (Apache forwards their posts to the old feedback
    // address here).
    // ###########################################################################################
    public sealed class FeedbackFormReaderTests : IDisposable
    {
        private readonly string thisRoot = Path.Combine(Path.GetTempPath(), "crt-feedback-form-tests", Guid.NewGuid().ToString("N"));

        public FeedbackFormReaderTests()
        {
            Directory.CreateDirectory(this.thisRoot);
        }

        public void Dispose()
        {
            try
            {
                Directory.Delete(this.thisRoot, recursive: true);
            }
            catch (IOException)
            {
                // A leftover temp folder is harmless.
            }
        }

        private string Incoming => Path.Combine(this.thisRoot, "incoming.zip");

        private async Task<FeedbackFormRead> ReadAsync(HttpContent content)
        {
            await using Stream body = await content.ReadAsStreamAsync();
            return await FeedbackFormReader.ReadAsync(content.Headers.ContentType?.ToString(), body, this.Incoming, FeedbackFormReader.BodyDeadline, CancellationToken.None);
        }

        internal static byte[] Zip(params (string Name, string Text)[] entries)
        {
            using var stream = new MemoryStream();

            using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach ((string name, string text) in entries)
                {
                    using Stream entry = archive.CreateEntry(name).Open();
                    entry.Write(Encoding.UTF8.GetBytes(text));
                }
            }

            return stream.ToArray();
        }

        [Fact]
        public async Task The_form_CRT_builds_is_read_field_for_field_with_its_zip_saved_where_asked()
        {
            byte[] zip = FeedbackFormReaderTests.Zip(("Classic-Repair-Toolbox.log", "line one"));

            using MultipartFormDataContent form = FeedbackContract.BuildForm("user@example.com", "The thumbnails flicker.", "2.6.0", new MemoryStream(zip));

            FeedbackFormRead read = await this.ReadAsync(form);

            Assert.False(read.IsRefused);
            Assert.Equal("user@example.com", read.Form!.Email);
            Assert.Equal("The thumbnails flicker.", read.Form.Feedback);
            Assert.Equal("2.6.0", read.Form.Version);
            Assert.Equal(this.Incoming, read.Form.AttachmentPath);
            Assert.Equal(zip, await File.ReadAllBytesAsync(this.Incoming));
        }

        // The pictures' widths (2026-10-15), as CRT sends them, are read as sent; without them the
        // form reads as it always has.
        [Fact]
        public async Task The_pictures_widths_CRT_sends_are_read_and_their_absence_is_nothing()
        {
            string widths = FeedbackComposition.PictureWidthsText([("pasted-image-1.png", 640)]);

            using MultipartFormDataContent with = FeedbackContract.BuildForm(string.Empty, "[pasted-image-1.png]", "3.1.0", attachmentZip: null, widths);
            FeedbackFormRead read = await this.ReadAsync(with);

            Assert.Equal(widths, read.Form!.PictureWidths);
            Assert.Equal(640, FeedbackComposition.ReadPictureWidths(read.Form.PictureWidths)["pasted-image-1.png"]);

            File.Delete(this.Incoming);
            using MultipartFormDataContent without = FeedbackContract.BuildForm(string.Empty, "Words.", "3.1.0", attachmentZip: null);
            Assert.Equal("", (await this.ReadAsync(without)).Form!.PictureWidths);
        }

        // The device the phone and tablet app sends beside the form (2026-12-17) is read as sent,
        // each capped; CRT's Feedback tab sends none, and its form reads as it always has.
        [Fact]
        public async Task The_device_the_app_sends_is_read_and_its_absence_is_nothing()
        {
            using MultipartFormDataContent with = FeedbackContract.BuildForm(string.Empty, "Words.", "mobile version 1.1.0", attachmentZip: null);
            with.Add(new StringContent("iPad (8th generation)"), FeedbackContract.HardwareField);
            with.Add(new StringContent("26.6.2"), FeedbackContract.OsField);
            FeedbackFormRead read = await this.ReadAsync(with);

            Assert.Equal("iPad (8th generation)", read.Form!.Hardware);
            Assert.Equal("26.6.2", read.Form.Os);
            Assert.Equal("Words.", read.Form.Feedback);

            File.Delete(this.Incoming);
            using MultipartFormDataContent long_ = FeedbackContract.BuildForm(string.Empty, "Words.", "3.1.0", attachmentZip: null);
            long_.Add(new StringContent(new string('x', 5000)), FeedbackContract.HardwareField);
            Assert.Equal(200, (await this.ReadAsync(long_)).Form!.Hardware.Length);

            File.Delete(this.Incoming);
            using MultipartFormDataContent without = FeedbackContract.BuildForm(string.Empty, "Words.", "3.1.0", attachmentZip: null);
            FeedbackForm plain = (await this.ReadAsync(without)).Form!;
            Assert.Equal("", plain.Hardware);
            Assert.Equal("", plain.Os);
        }

        [Fact]
        public async Task Without_files_attached_there_is_no_zip()
        {
            using MultipartFormDataContent form = FeedbackContract.BuildForm(string.Empty, "Just a thought.", "2.6.0", attachmentZip: null);

            FeedbackFormRead read = await this.ReadAsync(form);

            Assert.Null(read.Form!.AttachmentPath);
            Assert.False(File.Exists(this.Incoming));
        }

        // The names and file name CRT has always sent, written out literally: this is what every CRT
        // already installed sends, and it must keep working once Apache forwards it here.
        [Fact]
        public async Task The_form_older_CRTs_send_is_still_read()
        {
            byte[] zip = FeedbackFormReaderTests.Zip(("photo.jpg", "jpeg"));

            using var form = new MultipartFormDataContent
            {
                { new StringContent("old@example.com"), "email" },
                { new StringContent("Sent from 2.4.0."), "feedback" },
                { new StringContent("2.4.0"), "version" }
            };

            var file = new ByteArrayContent(zip);
            file.Headers.ContentType = new MediaTypeHeaderValue("application/zip");
            form.Add(file, "attachmentFile", "FeedbackPayload.zip");

            FeedbackFormRead read = await this.ReadAsync(form);

            Assert.Equal("old@example.com", read.Form!.Email);
            Assert.Equal("Sent from 2.4.0.", read.Form.Feedback);
            Assert.Equal("2.4.0", read.Form.Version);
            Assert.Equal(zip, await File.ReadAllBytesAsync(this.Incoming));
            Assert.Equal("Success", FeedbackContract.SuccessAnswer);
        }

        [Fact]
        public async Task A_feedback_text_is_kept_up_to_its_limit()
        {
            string longText = new string('x', FeedbackContract.MaximumFeedbackCharacters + 500);

            using MultipartFormDataContent form = FeedbackContract.BuildForm(string.Empty, longText, "2.6.0", attachmentZip: null);

            FeedbackFormRead read = await this.ReadAsync(form);

            Assert.Equal(FeedbackContract.MaximumFeedbackCharacters, read.Form!.Feedback.Length);
        }

        [Fact]
        public async Task A_body_that_is_not_a_form_is_refused_with_415()
        {
            using var json = new StringContent("{\"feedback\":\"hi\"}", Encoding.UTF8, "application/json");

            FeedbackFormRead read = await this.ReadAsync(json);

            Assert.True(read.IsRefused);
            Assert.Equal(415, read.RefusalStatus);
        }

        // ###########################################################################################
        // *** A BODY THAT STOPS COMING IS ENDED BY THE DEADLINE, AND SAID (code review, 2026-12-07 -
        // Security). *** An upload holds a place of the feedback route's gate (four from everybody)
        // while its body arrives, and nothing ended a body that trickled - two connections held every
        // place for days and every CRT's feedback was refused. Here the attachment's part begins and
        // then nothing more comes: the read gives up at its deadline with a 408 in words, and the
        // half-written zip is gone. (Bounded by WaitAsync, so the test fails rather than hangs.)
        // ###########################################################################################
        [Fact]
        public async Task A_body_that_stops_arriving_is_refused_at_the_deadline_and_its_zip_removed()
        {
            const string boundary = "crt-test-boundary";
            byte[] start = Encoding.ASCII.GetBytes(
                $"--{boundary}\r\n" +
                $"Content-Disposition: form-data; name=\"{FeedbackContract.AttachmentField}\"; filename=\"FeedbackPayload.zip\"\r\n" +
                "Content-Type: application/zip\r\n\r\n" +
                "PK partial zip bytes");

            await using var body = new StallingStream(start);

            FeedbackFormRead read = await FeedbackFormReader
                .ReadAsync($"multipart/form-data; boundary={boundary}", body, this.Incoming, TimeSpan.FromMilliseconds(200), CancellationToken.None)
                .WaitAsync(TimeSpan.FromSeconds(10));

            Assert.True(read.IsRefused);
            Assert.Equal(408, read.RefusalStatus);
            Assert.Equal(FeedbackFormReader.TooSlow, read.RefusalReason);
            Assert.False(File.Exists(this.Incoming));
        }

        // The request itself ended (the sender hung up) is no "too slow": it is cancelled, as before.
        [Fact]
        public async Task A_read_the_request_cancels_is_cancelled_not_called_too_slow()
        {
            const string boundary = "crt-test-boundary";
            byte[] start = Encoding.ASCII.GetBytes($"--{boundary}\r\nContent-Disposition: form-data; name=\"feedback\"\r\n\r\nWords");

            await using var body = new StallingStream(start);
            using var request = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => FeedbackFormReader
                .ReadAsync($"multipart/form-data; boundary={boundary}", body, this.Incoming, TimeSpan.FromHours(1), request.Token)
                .WaitAsync(TimeSpan.FromSeconds(10)));
        }

        // A body that gives its first bytes and then waits for ever - until the read is cancelled.
        private sealed class StallingStream(byte[] start) : Stream
        {
            private int thisPosition;

            public override bool CanRead => true;

            public override bool CanSeek => false;

            public override bool CanWrite => false;

            public override long Length => throw new NotSupportedException();

            public override long Position
            {
                get => throw new NotSupportedException();
                set => throw new NotSupportedException();
            }

            public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
            {
                if (this.thisPosition < start.Length)
                {
                    int count = Math.Min(buffer.Length, start.Length - this.thisPosition);
                    start.AsMemory(this.thisPosition, count).CopyTo(buffer);
                    this.thisPosition += count;
                    return count;
                }

                await Task.Delay(Timeout.Infinite, cancellationToken);
                return 0;
            }

            public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
                this.ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();

            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

            public override void Flush()
            {
            }

            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

            public override void SetLength(long value) => throw new NotSupportedException();

            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        }
    }
}
