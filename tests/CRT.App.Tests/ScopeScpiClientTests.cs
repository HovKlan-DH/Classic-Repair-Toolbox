using System.Text;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// ScopeScpiClient's reading of an oscilloscope's answers - read off a stream in memory, no network (test rule 6): the
// connection itself is the untested boundary, the reading of what comes over it is not.
//
// *** NO MORE THAN AN OSCILLOSCOPE SENDS (code review, 2026-12-07, Security). *** A binary block's header, up to nine digits,
// was trusted and that many bytes set aside - twice - before a byte of the payload came, and a line grew for as long as bytes
// came with no line feed: a faulty device, or anything answering at the address typed, had CRT set aside gigabytes. A block
// over ScopeScpiClient.MostBlockBytes and a line over MostLineBytes are refused.
// ###########################################################################################
public sealed class ScopeScpiClientTests
{
    private static MemoryStream Answer(string text) => new(Encoding.ASCII.GetBytes(text));

    [Fact]
    public async Task A_binary_block_is_read_whole_with_its_header()
    {
        using MemoryStream stream = Answer("#15ABCDE\n");

        byte[] block = await ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None);

        Assert.Equal("#15ABCDE", Encoding.ASCII.GetString(block));
    }

    [Fact]
    public async Task A_binary_block_longer_than_any_oscilloscope_sends_is_refused_before_it_is_read()
    {
        // 300,000,000 bytes announced, ten sent: refused for its size, never read as far as the stream's end.
        using MemoryStream stream = Answer("#9300000000ABCDEFGHIJ");

        var refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));

        Assert.Contains("more than", refused.Message, StringComparison.Ordinal);
    }

    // Siglent's older command set echoes the question's header before the block, its first firmware for the newer one "DAT2,".
    [Theory]
    [InlineData("C1:WF DAT2,#9000000005ABCDE\n\n")]
    [InlineData("DAT2,#9000000005ABCDE\n\n")]
    [InlineData("C1:WF ALL,#9000000005ABCDE")]
    public async Task The_words_a_scope_says_before_a_block_are_passed_over(string answer)
    {
        using MemoryStream stream = Answer(answer);

        byte[] block = await ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None);

        Assert.Equal("#9000000005ABCDE", Encoding.ASCII.GetString(block));
    }

    // An answer in words where a block was asked for is no block - and its line is read to its end, so the next answer is the next
    // question's own.
    [Fact]
    public async Task A_line_of_words_is_no_block_and_is_read_to_its_end()
    {
        using MemoryStream stream = Answer("command error\n1\n");

        await Assert.ThrowsAsync<InvalidOperationException>(() => ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));

        Assert.Equal("1", await ScopeScpiClient.ReadLineAsync(stream, CancellationToken.None));
    }

    [Fact]
    public async Task No_more_than_a_few_words_are_passed_over_before_a_block()
    {
        using MemoryStream stream = Answer(new string('x', ScopeScpiClient.MostBlockHeadBytes + 1) + "#15ABCDE\n");

        await Assert.ThrowsAsync<InvalidOperationException>(() => ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));

        // Refused within its limit: what follows was not read.
        Assert.True(stream.Position <= ScopeScpiClient.MostBlockHeadBytes + 1);
    }

    [Fact]
    public async Task A_line_is_read_without_its_end()
    {
        using MemoryStream stream = Answer("RIGOL TECHNOLOGIES,DS2202A\r\nnext");

        Assert.Equal("RIGOL TECHNOLOGIES,DS2202A", await ScopeScpiClient.ReadLineAsync(stream, CancellationToken.None));
    }

    [Fact]
    public async Task A_line_that_never_ends_is_refused_past_its_limit()
    {
        using var stream = new MemoryStream(Enumerable.Repeat((byte)'1', ScopeScpiClient.MostLineBytes + 1).ToArray());

        await Assert.ThrowsAsync<IOException>(() => ScopeScpiClient.ReadLineAsync(stream, CancellationToken.None));
    }
}
