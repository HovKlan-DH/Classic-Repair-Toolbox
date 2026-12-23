using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    public sealed class ScopeScpiClient : IScopeClient, IAsyncDisposable
    {
        private readonly TcpClient thisClient = new();
        private NetworkStream? thisStream;

        // Grace period for the trailing CR/LF of a binary block to arrive before giving up on it.
        // Only ever paid in full by a scope that sends no terminator at all.
        private const int BinaryBlockTerminatorTimeoutMilliseconds = 1000;
        private const int BinaryBlockTerminatorPollMilliseconds = 5;

        // The last command written - what a failure names (IScopeClient.LastSent).
        public string LastSent { get; private set; } = string.Empty;

        // ###########################################################################################
        // Connects to the target scope over TCP and prepares the SCPI network stream.
        //
        // EVERY COMMAND GOES OUT AT ONCE (NoDelay): with Nagle's algorithm on - .NET's default - a command written while the
        // one before is not yet acknowledged waits for that acknowledgement, and a command with no answer gets one only
        // when the oscilloscope's network stack gets round to it. Measured on a DS2202A, 2026-12-01: reading its deep memory
        // as ":WAVeform:STARt", ":WAVeform:STOP" and ":WAVeform:DATA?" a block, 1M points took 5.41 s with Nagle and 5.04 s
        // without - the same as all three in one write. A command and the "*OPC?" after it waited the same way.
        // ###########################################################################################
        public async Task ConnectAsync(string host, int port, CancellationToken cancellationToken)
        {
            this.thisClient.NoDelay = true;
            await this.thisClient.ConnectAsync(host, port, cancellationToken);
            this.thisStream = this.thisClient.GetStream();
        }

        // ###########################################################################################
        // Sends a single SCPI command line to the connected scope.
        // ###########################################################################################
        public async Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            string normalizedCommand = commandText.EndsWith("\n", StringComparison.Ordinal)
                ? commandText
                : commandText + "\n";

            byte[] payload = Encoding.ASCII.GetBytes(normalizedCommand);
            this.LastSent = normalizedCommand.TrimEnd('\n', '\r');
            await this.thisStream.WriteAsync(payload.AsMemory(0, payload.Length), cancellationToken);
            await this.thisStream.FlushAsync(cancellationToken);
        }

        // ###########################################################################################
        // Sends a SCPI query command and reads a single line response from the scope.
        // ###########################################################################################
        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.DropStaleLineEnds();
            await this.SendAsync(commandText, cancellationToken);
            return await this.ReadLineAsync(cancellationToken);
        }

        // ###########################################################################################
        // LINE ENDS LEFT OVER FROM THE ANSWER BEFORE, taken away before a question is sent. Siglent's scopes end a block of points with
        // TWO line feeds ("0A 0A", their programming guides), and the one after a block is waited for and whatever else has arrived by
        // then dropped (DiscardBinaryBlockTerminatorAsync) - but a second one still on its way then would be read as the next
        // question's answer, an empty line, and every answer after it would be the one before. Only CR and LF, only what has
        // arrived, and looked at before it is taken: nothing else can be waiting, as no answer comes unasked, and anything else stays
        // for whoever reads next. Never there on a scope that ends a block once - Rigol's.
        // ###########################################################################################
        private void DropStaleLineEnds()
        {
            if (this.thisStream is not { } stream)
            {
                return;
            }

            var one = new byte[1];

            while (stream.DataAvailable
                   && stream.Socket.Receive(one, 0, 1, SocketFlags.Peek) == 1
                   && one[0] is (byte)'\r' or (byte)'\n')
            {
                stream.Socket.Receive(one, 0, 1, SocketFlags.None);
            }
        }

        // ###########################################################################################
        // Sends a SCPI query command and reads a definite-length binary block response.
        // Returns the raw SCPI block including its header - or a picture of the screen sent with none, as it came.
        // ###########################################################################################
        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            this.AskForBlockAsync(commandText, null, cancellationToken);

        // The same, the bytes that follow worked out from the length the block announces.
        public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
            this.AskForBlockAsync(commandText, bytesOf, cancellationToken);

        private async Task<byte[]> AskForBlockAsync(string commandText, Func<int, long>? bytesOf, CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            this.DropStaleLineEnds();
            await this.SendAsync(commandText, cancellationToken);

            byte[] rawBytes = await ScopeScpiClient.ReadBinaryBlockAsync(this.thisStream, bytesOf, cancellationToken);

            await this.DiscardBinaryBlockTerminatorAsync(cancellationToken);

            return rawBytes;
        }

        // ###########################################################################################
        // A definite-length binary block read off `stream` - "#", the count of length digits, the length, the payload - returned
        // whole, header included.
        //
        // *** NO MORE THAN AN OSCILLOSCOPE SENDS (code review, 2026-12-07, Security). *** The header's length, up to nine digits, was
        // trusted and set aside before a byte of the payload came, and then copied into a second array as large: a faulty device, or
        // anything answering at the address typed, had CRT set aside 2 GB. A block over MostBlockBytes is refused, and the payload is
        // read straight into the one array.
        //
        // A FEW WORDS BEFORE THE "#" ARE PASSED OVER: Siglent's older command set answers its waveform as "C1:WF DAT2,#9000000700..."
        // (the header it echoes, then the block), and its first firmware for the newer set "DAT2,#9...". At most MostBlockHeadBytes of
        // them, and never past a line's end - an answer in words where a block was asked for is still refused, its line read to its end
        // so that the next question gets its own answer.
        //
        // *** A PICTURE FILE WITH NO BLOCK ROUND IT IS READ TOO (second opinion on the commands, 2026-12-23). *** Every Siglent answers its
        // screen so - "SCDP" a BMP, ":PRINt? PNG" a PNG; their guides' own examples write the answer straight to a file - and is returned as
        // it came, with no header. Told by its first bytes, its end by the picture's own numbers.
        //
        // *** THE LENGTH ANNOUNCED IS NOT ALWAYS IN BYTES (code review, 2026-12-23). *** A Siglent SDS7000A, and a few firmwares of the SDS2000X
        // HD and the SDS2000X Plus, announce how many POINTS follow - of two bytes each - so half the block was read, and the rest of it
        // ended the session as extra data. Whoever knows the points hands `bytesOf` in, which says how many bytes follow the length
        // announced; the block then comes back under a header with that length, as it should have been sent.
        // ###########################################################################################
        internal static Task<byte[]> ReadBinaryBlockAsync(Stream stream, CancellationToken cancellationToken) =>
            ScopeScpiClient.ReadBinaryBlockAsync(stream, null, cancellationToken);

        internal static async Task<byte[]> ReadBinaryBlockAsync(Stream stream, Func<int, long>? bytesOf, CancellationToken cancellationToken)
        {
            byte[] header = new byte[2];
            byte[] first = await ScopeScpiClient.ReadExactlyAsync(stream, 1, cancellationToken);
            int passed = 0;

            if (first[0] == PngSignature[0])
            {
                return await ScopeScpiClient.ReadBarePngAsync(stream, cancellationToken);
            }

            if (first[0] == (byte)'B')
            {
                first = await ScopeScpiClient.ReadExactlyAsync(stream, 1, cancellationToken);
                passed++;

                if (first[0] == (byte)'M')
                {
                    return await ScopeScpiClient.ReadBareBmpAsync(stream, cancellationToken);
                }
            }

            while (first[0] != (byte)'#')
            {
                if (first[0] == (byte)'\n' || passed >= ScopeScpiClient.MostBlockHeadBytes)
                {
                    throw new InvalidOperationException("Expected SCPI binary block response");
                }

                passed++;
                first = await ScopeScpiClient.ReadExactlyAsync(stream, 1, cancellationToken);
            }

            header[0] = first[0];
            header[1] = (await ScopeScpiClient.ReadExactlyAsync(stream, 1, cancellationToken))[0];

            int lengthDigits = header[1] - (byte)'0';

            if (lengthDigits < 1 || lengthDigits > 9)
            {
                throw new InvalidOperationException("Invalid SCPI binary block length header");
            }

            byte[] payloadLengthBytes = await ScopeScpiClient.ReadExactlyAsync(stream, lengthDigits, cancellationToken);
            string payloadLengthText = Encoding.ASCII.GetString(payloadLengthBytes);

            if (!int.TryParse(payloadLengthText, out int announced) || announced < 0)
            {
                throw new InvalidOperationException("Invalid SCPI binary block payload length");
            }

            long payloadLength = bytesOf is null ? announced : bytesOf(announced);
            ScopeScpiClient.RefuseOver(payloadLength, "a block");

            // The header as it was sent - or, where another number of bytes follows, one that says so.
            byte[] head = payloadLength == announced
                ? [header[0], header[1], .. payloadLengthBytes]
                : Encoding.ASCII.GetBytes($"#9{payloadLength.ToString("D9", CultureInfo.InvariantCulture)}");
            var rawBytes = new byte[head.Length + payloadLength];
            head.CopyTo(rawBytes, 0);
            await ScopeScpiClient.ReadExactlyIntoAsync(stream, rawBytes, head.Length, (int)payloadLength, cancellationToken);

            return rawBytes;
        }

        private static readonly byte[] PngSignature = [0x89, (byte)'P', (byte)'N', (byte)'G', (byte)'\r', (byte)'\n', 0x1A, (byte)'\n'];

        // A BMP's file header (14 bytes) and the start of the header after it, down to its compression - what says how long it is.
        private const int BmpHeaderBytes = 34;

        // More pixels than any oscilloscope's screen has across or down.
        private const int MostPictureSide = ushort.MaxValue;

        // ###########################################################################################
        // A BMP off `stream`, whose "BM" has been read. AS LONG AS ITS ROWS, where its pixels are not compressed: where they begin, and
        // its rows of so many bits, each filled up to 4 bytes - the size its header names is a field not every device fills in. A
        // compressed one is as long as that size. Numbers that cannot be a screen's are refused (MostPictureSide), and so is one longer
        // than MostBlockBytes, before anything is set aside for it.
        // ###########################################################################################
        private static async Task<byte[]> ReadBareBmpAsync(Stream stream, CancellationToken cancellationToken)
        {
            var header = new byte[BmpHeaderBytes];
            header[0] = (byte)'B';
            header[1] = (byte)'M';
            await ScopeScpiClient.ReadExactlyIntoAsync(stream, header, 2, BmpHeaderBytes - 2, cancellationToken);

            long pixelsAt = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(10));
            long width = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(18));
            long height = Math.Abs((long)BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(22)));
            int bitsAPixel = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(28));
            int compression = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(30));

            // 0 none, 3 none with the colors' places named.
            long length = compression is 0 or 3
                ? pixelsAt + (height * (((width * bitsAPixel) + 31) / 32 * 4))
                : BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(2));

            if (pixelsAt < BmpHeaderBytes || width is <= 0 or > MostPictureSide || height is 0 or > MostPictureSide || bitsAPixel is 0 or > 32
                || length <= BmpHeaderBytes)
            {
                throw new InvalidOperationException("The oscilloscope's picture of its screen has no size CRT can read");
            }

            ScopeScpiClient.RefuseOver(length, "a picture");

            var picture = new byte[length];
            header.CopyTo(picture, 0);
            await ScopeScpiClient.ReadExactlyIntoAsync(stream, picture, BmpHeaderBytes, picture.Length - BmpHeaderBytes, cancellationToken);
            return picture;
        }

        // ###########################################################################################
        // A PNG off `stream`, whose first byte has been read: its signature, then its chunks - each a length, a name, so many bytes and
        // a checksum - to the one named IEND. No more than MostBlockBytes of it in all.
        // ###########################################################################################
        private static async Task<byte[]> ReadBarePngAsync(Stream stream, CancellationToken cancellationToken)
        {
            byte[] signature = await ScopeScpiClient.ReadExactlyAsync(stream, PngSignature.Length - 1, cancellationToken);

            if (!signature.AsSpan().SequenceEqual(PngSignature.AsSpan(1)))
            {
                throw new InvalidOperationException("Expected SCPI binary block response");
            }

            using var picture = new MemoryStream();
            picture.Write(PngSignature);

            while (true)
            {
                byte[] head = await ScopeScpiClient.ReadExactlyAsync(stream, 8, cancellationToken);
                long length = BinaryPrimitives.ReadUInt32BigEndian(head);
                ScopeScpiClient.RefuseOver(picture.Length + head.Length + length + 4, "a picture");

                picture.Write(head);
                picture.Write(await ScopeScpiClient.ReadExactlyAsync(stream, (int)length + 4, cancellationToken));

                if (head.AsSpan(4).SequenceEqual("IEND"u8))
                {
                    return picture.ToArray();
                }
            }
        }

        private static void RefuseOver(long bytes, string what)
        {
            if (bytes > ScopeScpiClient.MostBlockBytes)
            {
                throw new InvalidOperationException(
                    $"The oscilloscope announced {what} of {bytes:N0} bytes - more than the {ScopeScpiClient.MostBlockBytes:N0} CRT reads");
            }
        }

        // The longest binary block read - far more than a screen picture or a block of a deep capture's memory.
        internal const int MostBlockBytes = 256 * 1024 * 1024;

        // The most bytes passed over before a block's "#" - a header a scope echoes is a dozen or two.
        internal const int MostBlockHeadBytes = 64;

        // The longest line read - every answer CRT asks for as a line is a word, a number or a preamble's ten.
        internal const int MostLineBytes = 16 * 1024 * 1024;

        // ###########################################################################################
        // Consumes the trailing CR/LF terminator that may follow a SCPI binary block response.
        //
        // DataAvailable only reports bytes already sitting in the local receive buffer, so testing
        // it once races the network: after a multi-segment binary transfer (a screenshot is often
        // hundreds of KB) the trailing CR/LF is regularly still in flight. Leaving it in the socket
        // desyncs the whole session - the next QueryLineAsync reads that stale newline and returns
        // an empty string, shifting every later response by one.
        //
        // So wait a bounded time for the terminator instead, while still tolerating scopes that
        // send none. A read is only ever started once a byte is already buffered, so giving up on
        // the deadline can never leave a pending read that would steal the next response's bytes.
        // ###########################################################################################
        private async Task DiscardBinaryBlockTerminatorAsync(CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            var terminatorBuffer = new byte[1];
            bool hasConsumedLineFeed = false;
            long deadlineTicks = Environment.TickCount64 + BinaryBlockTerminatorTimeoutMilliseconds;

            // LF is the SCPI message terminator, so a bare CR means the LF is still coming.
            while (!hasConsumedLineFeed && Environment.TickCount64 < deadlineTicks)
            {
                if (!this.thisStream.DataAvailable)
                {
                    await Task.Delay(BinaryBlockTerminatorPollMilliseconds, cancellationToken);
                    continue;
                }

                int read = await this.thisStream.ReadAsync(terminatorBuffer.AsMemory(0, 1), cancellationToken);
                if (read == 0)
                {
                    return;
                }

                if (terminatorBuffer[0] != (byte)'\r' &&
                    terminatorBuffer[0] != (byte)'\n')
                {
                    throw new InvalidOperationException("Unexpected extra data after SCPI binary block");
                }

                hasConsumedLineFeed = terminatorBuffer[0] == (byte)'\n';
            }

            // Drain any further terminator bytes that are already buffered, without waiting for
            // more to arrive. Nothing else can legitimately be queued here: the caller only sends
            // the next command after this returns, so responses are never pipelined.
            while (this.thisStream.DataAvailable)
            {
                int read = await this.thisStream.ReadAsync(terminatorBuffer.AsMemory(0, 1), cancellationToken);
                if (read == 0)
                {
                    return;
                }

                if (terminatorBuffer[0] != (byte)'\r' &&
                    terminatorBuffer[0] != (byte)'\n')
                {
                    throw new InvalidOperationException("Unexpected extra data after SCPI binary block");
                }
            }
        }

        // ###########################################################################################
        // Reads a single line response from the network stream, trimming CR/LF terminators.
        // ###########################################################################################
        private Task<string> ReadLineAsync(CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            return ScopeScpiClient.ReadLineAsync(this.thisStream, cancellationToken);
        }

        // ###########################################################################################
        // A line read off `stream`, its CR/LF taken off.
        //
        // *** NO LONGER THAN MostLineBytes (code review, 2026-12-07, Security). *** It grew for as long as bytes came with no line
        // feed among them.
        // ###########################################################################################
        internal static async Task<string> ReadLineAsync(Stream stream, CancellationToken cancellationToken)
        {
            var bytes = new List<byte>();
            var singleByte = new byte[1];

            while (true)
            {
                int read = await stream.ReadAsync(singleByte.AsMemory(0, 1), cancellationToken);

                // Closed by the scope before it said anything: no answer, said as that - an empty line read as an
                // answer hid why nothing worked (owner report, 2026-11-07: the scope ended every new connection at once).
                if (read == 0 && bytes.Count == 0)
                {
                    throw new System.IO.IOException("The oscilloscope closed the connection without answering");
                }

                if (read == 0)
                {
                    break;
                }

                if (singleByte[0] == (byte)'\n')
                {
                    break;
                }

                if (singleByte[0] != (byte)'\r')
                {
                    if (bytes.Count >= ScopeScpiClient.MostLineBytes)
                    {
                        throw new IOException($"The oscilloscope's answer ran past {ScopeScpiClient.MostLineBytes:N0} bytes with no end of line");
                    }

                    bytes.Add(singleByte[0]);
                }
            }

            return Encoding.ASCII.GetString(bytes.ToArray());
        }

        // ###########################################################################################
        // Reads the exact number of bytes requested from the network stream.
        // ###########################################################################################
        private static async Task<byte[]> ReadExactlyAsync(Stream stream, int byteCount, CancellationToken cancellationToken)
        {
            var buffer = new byte[byteCount];
            await ScopeScpiClient.ReadExactlyIntoAsync(stream, buffer, 0, byteCount, cancellationToken);
            return buffer;
        }

        // `byteCount` bytes read into `buffer` from `start`.
        private static async Task ReadExactlyIntoAsync(Stream stream, byte[] buffer, int start, int byteCount, CancellationToken cancellationToken)
        {
            int offset = 0;

            while (offset < byteCount)
            {
                int read = await stream.ReadAsync(
                    buffer.AsMemory(start + offset, byteCount - offset),
                    cancellationToken);

                if (read == 0)
                {
                    throw new InvalidOperationException("Unexpected end of SCPI network stream");
                }

                offset += read;
            }
        }

        // ###########################################################################################
        // Closes the current SCPI network session and releases socket resources.
        // ###########################################################################################
        public ValueTask DisposeAsync()
        {
            this.thisStream?.Dispose();
            this.thisClient.Dispose();
            return ValueTask.CompletedTask;
        }
    }
}