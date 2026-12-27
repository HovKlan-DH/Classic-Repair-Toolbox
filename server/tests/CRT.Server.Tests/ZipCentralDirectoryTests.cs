using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using CRT.Server.Handlers.Feedback;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // ZipCentralDirectory - counting a zip's entries without ZipArchive, so a zip of millions of
    // empty records is refused before ZipArchive builds an object for each (code review, 2026-10-04).
    // ###########################################################################################
    public sealed class ZipCentralDirectoryTests : IDisposable
    {
        private readonly string thisRoot = Path.Combine(Path.GetTempPath(), "crt-zip-directory-tests", Guid.NewGuid().ToString("N"));

        public ZipCentralDirectoryTests()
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

        private string Zip(int entries, string? comment = null)
        {
            string path = Path.Combine(this.thisRoot, $"{Guid.NewGuid():N}.zip");

            using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                for (int index = 0; index < entries; index++)
                {
                    using Stream entry = archive.CreateEntry($"folder/file {index}.txt").Open();
                    entry.Write(Encoding.UTF8.GetBytes($"file {index}"));
                }

                if (comment is not null)
                    archive.Comment = comment;
            }

            return path;
        }

        [Fact]
        public void Every_record_is_counted_while_the_count_is_within_the_limit()
        {
            Assert.Equal(7L, ZipCentralDirectory.CountRecords(this.Zip(7), limit: 10));
            Assert.Equal(7L, ZipCentralDirectory.CountRecords(this.Zip(7), limit: 7));
        }

        // The walk stops one past the limit - which is how a caller tells "too many" - rather than
        // reading the rest of a directory that may hold millions.
        [Fact]
        public void Counting_stops_one_past_the_limit()
        {
            Assert.Equal(4L, ZipCentralDirectory.CountRecords(this.Zip(50), limit: 3));
        }

        // The end record is found behind a zip comment too - searched back from the end, as
        // ZipArchive searches for it.
        [Fact]
        public void A_zip_with_a_comment_is_counted_too()
        {
            Assert.Equal(5L, ZipCentralDirectory.CountRecords(this.Zip(5, comment: "Sent from CRT."), limit: 100));
        }

        [Fact]
        public void An_empty_zip_holds_nothing()
        {
            Assert.Equal(0L, ZipCentralDirectory.CountRecords(this.Zip(0), limit: 100));
        }

        // Not a zip, or no file at all: no answer, so ZipArchive says what is wrong in its own words.
        [Fact]
        public void A_file_that_is_not_a_zip_or_is_not_there_has_no_count()
        {
            string notAZip = Path.Combine(this.thisRoot, "not.zip");
            File.WriteAllText(notAZip, "not a zip at all, and long enough to hold an end record's worth of bytes");

            Assert.Null(ZipCentralDirectory.CountRecords(notAZip, limit: 100));
            Assert.Null(ZipCentralDirectory.CountRecords(Path.Combine(this.thisRoot, "missing.zip"), limit: 100));
        }

        // A record that does not begin with a header's signature ends the walk, as it ends
        // ZipArchive's - everything after it is not read as a record.
        [Fact]
        public void A_damaged_record_ends_the_count()
        {
            string path = this.Zip(3);
            byte[] bytes = File.ReadAllBytes(path);
            int directory = BitConverter.ToInt32(bytes, bytes.Length - 22 + 16);
            bytes[directory] = 0;
            File.WriteAllBytes(path, bytes);

            Assert.Equal(0L, ZipCentralDirectory.CountRecords(path, limit: 100));
        }

        // ###########################################################################################
        // *** ZipArchive FOLLOWS THE ZIP64 RECORD WHEN THE END RECORD'S DISK NUMBER OR ENTRY COUNT IS
        // ALL ONES, NOT ONLY ITS OFFSET (code review, 2026-12-07 - Security). *** The counter followed
        // it only for an offset of 0xFFFFFFFF, so an end record with 0xFFFF entries and its offset at
        // bytes that are no record counted 0 - while ZipArchive took the directory's start and count
        // from the ZIP64 record and built an object for every record there: an anonymous 256 MB
        // feedback upload made millions of them. The zip below is read by ZipArchive (asserted, so
        // the test stays about what ZipArchive really does); the counter must see its records.
        // ###########################################################################################
        [Fact]
        public void A_zip64_record_named_by_an_entry_count_of_all_ones_is_followed_and_its_records_counted()
        {
            string path = this.Zip(10);
            ZipCentralDirectoryTests.RewriteAsZip64(path, declaredEntries: 10, endEntries: 0xFFFF, endOffset: 0);

            using (ZipArchive archive = ZipFile.OpenRead(path))
                Assert.Equal(10, archive.Entries.Count);

            Assert.True(ZipCentralDirectory.CountRecords(path, limit: 3) > 3);
            Assert.Equal(10L, ZipCentralDirectory.CountRecords(path, limit: 100));
        }

        // The disk number of all ones names the ZIP64 record too, in ZipArchive.
        [Fact]
        public void A_zip64_record_named_by_a_disk_number_of_all_ones_is_followed_and_its_records_counted()
        {
            string path = this.Zip(10);
            ZipCentralDirectoryTests.RewriteAsZip64(path, declaredEntries: 10, endEntries: 10, endOffset: 0, endDisk: 0xFFFF);

            using (ZipArchive archive = ZipFile.OpenRead(path))
                Assert.Equal(10, archive.Entries.Count);

            Assert.True(ZipCentralDirectory.CountRecords(path, limit: 3) > 3);
        }

        // ###########################################################################################
        // *** WHAT A ZIP DECLARES IS HELD TO THE LIMIT TOO, WHATEVER THE WALK COUNTS (code review,
        // 2026-12-07 - Security). *** ZipArchive builds an entry per record until it has one more
        // than the count declared - so a declared count within the limit bounds what it builds even
        // where the walk and ZipArchive might start at different places. A ZIP64 record declaring
        // millions over two records, and a plain end record declaring 50 over two, are refused.
        // ###########################################################################################
        [Fact]
        public void A_zip_declaring_more_entries_than_the_limit_is_refused_whatever_its_records()
        {
            string zip64 = this.Zip(2);
            ZipCentralDirectoryTests.RewriteAsZip64(zip64, declaredEntries: 5_800_000, endEntries: 0xFFFF, endOffset: 0);

            Assert.True(ZipCentralDirectory.CountRecords(zip64, limit: 3) > 3);

            string plain = this.Zip(2);
            byte[] bytes = File.ReadAllBytes(plain);
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(bytes.Length - 22 + 8), 50);
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(bytes.Length - 22 + 10), 50);
            File.WriteAllBytes(plain, bytes);

            Assert.True(ZipCentralDirectory.CountRecords(plain, limit: 3) > 3);
            Assert.Equal(2L, ZipCentralDirectory.CountRecords(plain, limit: 100));
        }

        // ###########################################################################################
        // *** A ZIP CLAIMING ZIP64 WITH NO LOCATOR RIGHT BEFORE ITS END RECORD IS REFUSED (code review,
        // 2026-12-07 - Security). *** .NET 10's ZipArchive looks for the locator there and nowhere else
        // (measured: four bytes off and it is not found), but ZipArchive has looked further back in
        // other versions - so the counter does not bet on where a runtime looks. Such a zip is
        // damaged to ZipArchive as well (asserted), and CRT never makes one.
        // ###########################################################################################
        [Fact]
        public void A_zip_claiming_zip64_with_its_locator_away_from_the_end_record_is_refused()
        {
            string path = this.Zip(10);
            ZipCentralDirectoryTests.RewriteAsZip64(path, declaredEntries: 10, endEntries: 10, endOffset: uint.MaxValue, gapBeforeEnd: 4);

            Assert.Throws<InvalidDataException>(() =>
            {
                using ZipArchive archive = ZipFile.OpenRead(path);
                _ = archive.Entries.Count;
            });

            Assert.True(ZipCentralDirectory.CountRecords(path, limit: 100) > 100);
        }

        // ###########################################################################################
        // Rewrites a zip made by ZipArchive (no comment) so its directory is named by a ZIP64 end
        // record and locator: the ZIP64 record names the real directory and `declaredEntries`, and the
        // plain end record says `endEntries`, `endOffset` and `endDisk` - with `gapBeforeEnd` bytes
        // between the locator and the end record.
        // ###########################################################################################
        private static void RewriteAsZip64(string path, ulong declaredEntries, ushort endEntries, uint endOffset, ushort endDisk = 0, int gapBeforeEnd = 0)
        {
            byte[] original = File.ReadAllBytes(path);
            int end = original.Length - 22;
            uint directorySize = BinaryPrimitives.ReadUInt32LittleEndian(original.AsSpan(end + 12));
            uint directory = BinaryPrimitives.ReadUInt32LittleEndian(original.AsSpan(end + 16));

            using var stream = new MemoryStream();
            stream.Write(original, 0, end);

            long zip64End = stream.Position;
            byte[] record = new byte[56];
            BinaryPrimitives.WriteUInt32LittleEndian(record, 0x06064b50);
            BinaryPrimitives.WriteUInt64LittleEndian(record.AsSpan(4), 44);
            BinaryPrimitives.WriteUInt16LittleEndian(record.AsSpan(12), 45);
            BinaryPrimitives.WriteUInt16LittleEndian(record.AsSpan(14), 45);
            BinaryPrimitives.WriteUInt64LittleEndian(record.AsSpan(24), declaredEntries);
            BinaryPrimitives.WriteUInt64LittleEndian(record.AsSpan(32), declaredEntries);
            BinaryPrimitives.WriteUInt64LittleEndian(record.AsSpan(40), directorySize);
            BinaryPrimitives.WriteUInt64LittleEndian(record.AsSpan(48), directory);
            stream.Write(record);

            byte[] locator = new byte[20];
            BinaryPrimitives.WriteUInt32LittleEndian(locator, 0x07064b50);
            BinaryPrimitives.WriteUInt64LittleEndian(locator.AsSpan(8), (ulong)zip64End);
            BinaryPrimitives.WriteUInt32LittleEndian(locator.AsSpan(16), 1);
            stream.Write(locator);
            stream.Write(new byte[gapBeforeEnd]);

            byte[] endRecord = new byte[22];
            BinaryPrimitives.WriteUInt32LittleEndian(endRecord, 0x06054b50);
            BinaryPrimitives.WriteUInt16LittleEndian(endRecord.AsSpan(4), endDisk);
            BinaryPrimitives.WriteUInt16LittleEndian(endRecord.AsSpan(6), endDisk);
            BinaryPrimitives.WriteUInt16LittleEndian(endRecord.AsSpan(8), endEntries);
            BinaryPrimitives.WriteUInt16LittleEndian(endRecord.AsSpan(10), endEntries);
            BinaryPrimitives.WriteUInt32LittleEndian(endRecord.AsSpan(12), directorySize);
            BinaryPrimitives.WriteUInt32LittleEndian(endRecord.AsSpan(16), endOffset);
            stream.Write(endRecord);

            File.WriteAllBytes(path, stream.ToArray());
        }
    }
}
