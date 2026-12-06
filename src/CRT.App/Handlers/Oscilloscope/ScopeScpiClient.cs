using System;
using System.Collections.Generic;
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
            await this.SendAsync(commandText, cancellationToken);
            return await this.ReadLineAsync(cancellationToken);
        }

        // ###########################################################################################
        // Sends a SCPI query command and reads a definite-length binary block response.
        // Returns the raw SCPI block including its header.
        // ###########################################################################################
        public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            await this.SendAsync(commandText, cancellationToken);

            byte[] hashByte = await this.ReadExactlyAsync(1, cancellationToken);
            if (hashByte[0] != (byte)'#')
            {
                throw new InvalidOperationException("Expected SCPI binary block response");
            }

            byte[] lengthDigitsByte = await this.ReadExactlyAsync(1, cancellationToken);
            int lengthDigits = lengthDigitsByte[0] - (byte)'0';

            if (lengthDigits < 1 || lengthDigits > 9)
            {
                throw new InvalidOperationException("Invalid SCPI binary block length header");
            }

            byte[] payloadLengthBytes = await this.ReadExactlyAsync(lengthDigits, cancellationToken);
            string payloadLengthText = Encoding.ASCII.GetString(payloadLengthBytes);

            if (!int.TryParse(payloadLengthText, out int payloadLength) || payloadLength < 0)
            {
                throw new InvalidOperationException("Invalid SCPI binary block payload length");
            }

            byte[] payloadBytes = await this.ReadExactlyAsync(payloadLength, cancellationToken);

            var rawBytes = new byte[2 + lengthDigits + payloadLength];
            rawBytes[0] = hashByte[0];
            rawBytes[1] = lengthDigitsByte[0];
            Buffer.BlockCopy(payloadLengthBytes, 0, rawBytes, 2, lengthDigits);
            Buffer.BlockCopy(payloadBytes, 0, rawBytes, 2 + lengthDigits, payloadLength);

            await this.DiscardBinaryBlockTerminatorAsync(cancellationToken);

            return rawBytes;
        }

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
        private async Task<string> ReadLineAsync(CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            var bytes = new List<byte>();
            var singleByte = new byte[1];

            while (true)
            {
                int read = await this.thisStream.ReadAsync(singleByte.AsMemory(0, 1), cancellationToken);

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
                    bytes.Add(singleByte[0]);
                }
            }

            return Encoding.ASCII.GetString(bytes.ToArray());
        }

        // ###########################################################################################
        // Reads the exact number of bytes requested from the network stream.
        // ###########################################################################################
        private async Task<byte[]> ReadExactlyAsync(int byteCount, CancellationToken cancellationToken)
        {
            if (this.thisStream == null)
            {
                throw new InvalidOperationException("No active oscilloscope session exists");
            }

            var buffer = new byte[byteCount];
            int offset = 0;

            while (offset < byteCount)
            {
                int read = await this.thisStream.ReadAsync(
                    buffer.AsMemory(offset, byteCount - offset),
                    cancellationToken);

                if (read == 0)
                {
                    throw new InvalidOperationException("Unexpected end of SCPI network stream");
                }

                offset += read;
            }

            return buffer;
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