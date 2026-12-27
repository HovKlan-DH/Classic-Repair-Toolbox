using System;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // The thin "talk to the scope" seam, exactly the same idea as IMiniproRunner: everything above
    // this line is command sequencing and response handling, which is hardware-agnostic and worth
    // testing; everything below it is a TCP socket, which is not.
    //
    // ScopeScpiClient is the real implementation and is deliberately left uncovered (see
    // .claude/CLAUDE.md's "deliberately not covered" list - real TCP is an I/O boundary). The
    // sequencing that used to be welded to it can now be driven against a fake that returns canned
    // responses, with no scope on the network.
    //
    // Only the three methods the Oscilloscope tab actually calls are here, and the last command sent. ConnectAsync and
    // DisposeAsync stay off the interface on purpose: they are connection lifecycle, owned by the
    // tab's connect path, and nothing in the sequencing logic calls them.
    // ###########################################################################################
    public interface IScopeClient
    {
        /// <summary>Sends a SCPI command that expects no response.</summary>
        Task SendAsync(string commandText, CancellationToken cancellationToken);

        /// <summary>Sends a SCPI query and reads a single line back.</summary>
        Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken);

        /// <summary>
        /// Sends a SCPI query and reads a definite-length binary block, returned raw INCLUDING its
        /// "#&lt;digits&gt;&lt;length&gt;" header - the screenshot dump path relies on the header
        /// still being present. A scope that sends a picture of its screen with no block round it
        /// (Siglent's) has the picture returned as it came.
        /// </summary>
        Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken);

        /// <summary>
        /// The same for a scope whose block may announce something else than its bytes (Siglent's: the number of points, of
        /// two bytes each): <paramref name="bytesOf"/> says how many bytes follow the length the block announces, and the
        /// block comes back with that length in its header. A fake that announces bytes need not know it - a client that
        /// stands before another hands it on.
        /// </summary>
        Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
            this.QueryBinaryBlockAsync(commandText, cancellationToken);

        /// <summary>
        /// The last command written to the oscilloscope, empty when not known - said with a failure, so the output names
        /// the command a scope left unanswered (ScopeFailureWording). A fake need not know it.
        /// </summary>
        string LastSent => string.Empty;
    }
}
