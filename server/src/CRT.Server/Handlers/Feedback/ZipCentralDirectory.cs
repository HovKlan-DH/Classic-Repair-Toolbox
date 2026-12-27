using System.Buffers.Binary;

namespace CRT.Server.Handlers.Feedback
{
    // ###########################################################################################
    // HOW MANY ENTRIES A ZIP'S CENTRAL DIRECTORY HOLDS, counted WITHOUT ZipArchive (code review,
    // 2026-10-04). ZipArchive builds an object for every central directory record the first time
    // its Entries are read, and only then compares the count with what the end record declared -
    // so a 250 MB zip that is nothing but empty records (~46 bytes each, five million of them) is
    // more than a gigabyte of objects before any limit of FeedbackFlow's could look at it. On the
    // anonymous feedback route that is a way to take the service down.
    //
    // This walks the records the way ZipArchive reads them - from the start the end record names,
    // for as long as each begins with a header's signature - and stops one past `limit`. Holding no
    // more than one record at a time, it costs a read of the directory and nothing else.
    //
    // A zip whose structure cannot be found is NOT refused here (null): ZipArchive then says what
    // is wrong with it, in the words the mail already uses.
    //
    // *** THE DIRECTORY IS FOUND AS ZipArchive FINDS IT, AND WHAT THE ZIP DECLARES COUNTS TOO (code
    // review, 2026-12-07 - Security). *** ZipArchive takes the directory's start and its count from
    // the ZIP64 end record whenever the plain end record's disk number, entry count OR offset is all
    // ones - the counter followed it for the offset alone, so an end record saying 0xFFFF entries,
    // its offset at bytes that are no record, counted 0 while ZipArchive built an entry for each of
    // millions of records the ZIP64 record named. Now it follows the ZIP64 record under the same
    // three conditions, and a zip DECLARING more than the limit is "too many" whatever the walk
    // finds: ZipArchive stops with an error once it has one entry more than the count declared, so a
    // declared count within the limit bounds what it builds even if the two ever start at different
    // places. A zip claiming ZIP64 with no locator right before its end record is "too many" too -
    // .NET 10 looks there alone (measured), but other versions have looked further back, and CRT
    // never makes such a zip.
    // ###########################################################################################
    public static class ZipCentralDirectory
    {
        private const uint EndSignature = 0x06054b50;
        private const uint Zip64LocatorSignature = 0x07064b50;
        private const uint Zip64EndSignature = 0x06064b50;
        private const uint HeaderSignature = 0x02014b50;

        private const int EndSize = 22;
        private const int Zip64LocatorSize = 20;
        private const int HeaderSize = 46;

        // The end record sits in the last 22 bytes plus a comment of up to 65,535.
        private const int EndSearchSize = ZipCentralDirectory.EndSize + ushort.MaxValue;

        // ###########################################################################################
        // The records counted, at most `limit + 1` (one past it says "too many" - also for a zip
        // declaring more than `limit`, or claiming ZIP64 with no locator where the format puts it);
        // null when the file cannot be read or has no end record to start from.
        // ###########################################################################################
        public static long? CountRecords(string zipPath, long limit)
        {
            try
            {
                using var file = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.Read, 64 * 1024);

                if (!ZipCentralDirectory.TryFindDirectory(file, out long start, out ulong declared))
                    return null;

                if (declared > (ulong)Math.Max(limit, 0))
                    return limit + 1;

                return ZipCentralDirectory.Count(file, start, limit);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return null;
            }
        }

        private static long Count(FileStream file, long start, long limit)
        {
            if (start < 0 || start >= file.Length)
                return 0;

            file.Seek(start, SeekOrigin.Begin);

            Span<byte> header = stackalloc byte[ZipCentralDirectory.HeaderSize];
            long count = 0;

            while (file.ReadAtLeast(header, header.Length, throwOnEndOfStream: false) == header.Length &&
                   BinaryPrimitives.ReadUInt32LittleEndian(header) == ZipCentralDirectory.HeaderSignature)
            {
                count++;

                if (count > limit)
                    return count;

                int variable =
                    BinaryPrimitives.ReadUInt16LittleEndian(header[28..]) +
                    BinaryPrimitives.ReadUInt16LittleEndian(header[30..]) +
                    BinaryPrimitives.ReadUInt16LittleEndian(header[32..]);

                file.Seek(variable, SeekOrigin.Current);
            }

            return count;
        }

        // ###########################################################################################
        // Where the central directory starts, and how many records the zip declares: the end
        // record's, or the ZIP64 end record's when the end record's disk number, entry count or
        // offset is all ones - ZipArchive's three conditions (ZipArchive.TryReadZip64EndOfCentral-
        // Directory) - and a ZIP64 locator sits right before it. Claiming ZIP64 without that locator
        // declares ulong.MaxValue, which the caller refuses.
        // ###########################################################################################
        private static bool TryFindDirectory(FileStream file, out long start, out ulong declared)
        {
            start = 0;
            declared = 0;

            if (file.Length < ZipCentralDirectory.EndSize)
                return false;

            int size = (int)Math.Min(file.Length, ZipCentralDirectory.EndSearchSize);
            byte[] tail = new byte[size];

            file.Seek(file.Length - size, SeekOrigin.Begin);

            if (file.ReadAtLeast(tail, size, throwOnEndOfStream: false) != size)
                return false;

            // The LAST end signature, as ZipArchive looks for it - searching back from the end.
            int end = -1;

            for (int at = size - ZipCentralDirectory.EndSize; at >= 0; at--)
            {
                if (BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(at)) == ZipCentralDirectory.EndSignature)
                {
                    end = at;
                    break;
                }
            }

            if (end < 0)
                return false;

            ushort disk = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(end + 4));
            ushort entries = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(end + 10));
            uint offset = BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(end + 16));
            start = offset;
            declared = entries;

            if (disk != ushort.MaxValue && entries != ushort.MaxValue && offset != uint.MaxValue)
                return true;

            // ZIP64: the locator is the 20 bytes before the end record, and names the ZIP64 end
            // record, whose entry count is at +32 and directory offset at +48. Too close to the
            // file's start for one, ZipArchive refuses the zip itself.
            long endInFile = file.Length - size + end;
            long locatorAt = endInFile - ZipCentralDirectory.Zip64LocatorSize;

            if (locatorAt < 0)
                return false;

            Span<byte> locator = stackalloc byte[ZipCentralDirectory.Zip64LocatorSize];
            file.Seek(locatorAt, SeekOrigin.Begin);

            if (file.ReadAtLeast(locator, locator.Length, throwOnEndOfStream: false) != locator.Length ||
                BinaryPrimitives.ReadUInt32LittleEndian(locator) != ZipCentralDirectory.Zip64LocatorSignature)
            {
                declared = ulong.MaxValue;
                return true;
            }

            // A ZIP64 record ZipArchive cannot read where the locator names it: ZipArchive refuses
            // the zip itself, in its own words.
            long zip64End = BinaryPrimitives.ReadInt64LittleEndian(locator[8..]);

            if (zip64End < 0 || zip64End > file.Length - 56)
                return false;

            Span<byte> record = stackalloc byte[56];
            file.Seek(zip64End, SeekOrigin.Begin);

            if (file.ReadAtLeast(record, record.Length, throwOnEndOfStream: false) != record.Length ||
                BinaryPrimitives.ReadUInt32LittleEndian(record) != ZipCentralDirectory.Zip64EndSignature)
            {
                return false;
            }

            declared = BinaryPrimitives.ReadUInt64LittleEndian(record[32..]);
            start = BinaryPrimitives.ReadInt64LittleEndian(record[48..]);
            return true;
        }
    }
}
