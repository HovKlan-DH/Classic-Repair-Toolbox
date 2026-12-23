using System.Text;
using CRT.Data.Tests;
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

    // ###########################################################################################
    // *** A LENGTH ANNOUNCED IN POINTS (code review, 2026-12-23). *** A Siglent SDS7000A announces how many points follow, of two bytes each:
    // half its block was read, and the rest ended the session. Whoever asks says how many bytes that is - and gets the block under a
    // header that is right, no longer than any other may be.
    // ###########################################################################################
    [Fact]
    public async Task A_block_that_announces_its_points_is_read_to_its_end_when_told_how_many_bytes_they_are()
    {
        using MemoryStream stream = Answer("#13ABCDEF\n");

        byte[] block = await ScopeScpiClient.ReadBinaryBlockAsync(stream, points => points * 2L, CancellationToken.None);

        Assert.Equal("#9000000006ABCDEF", Encoding.ASCII.GetString(block));
        Assert.Equal('\n', stream.ReadByte());
    }

    [Fact]
    public async Task A_block_told_to_be_as_long_as_it_announces_comes_back_as_it_was_sent()
    {
        using MemoryStream stream = Answer("#15ABCDE\n");

        Assert.Equal("#15ABCDE", Encoding.ASCII.GetString(await ScopeScpiClient.ReadBinaryBlockAsync(stream, bytes => bytes, CancellationToken.None)));
    }

    [Fact]
    public async Task A_block_longer_than_any_oscilloscope_sends_is_refused_however_its_length_is_worked_out()
    {
        using MemoryStream stream = Answer("#9200000000ABCDEFGHIJ");

        await Assert.ThrowsAsync<InvalidOperationException>(
            () => ScopeScpiClient.ReadBinaryBlockAsync(stream, points => points * 2L, CancellationToken.None));
    }

    // The interface's own answer to it reads the length as bytes: a connection, or a wrapper round one, that leaves it out would
    // read half a block again.
    [Fact]
    public void Every_connection_of_CRTs_reads_such_a_block_itself()
    {
        Type[] connections = [.. typeof(IScopeClient).Assembly.GetTypes()
            .Where(type => type is { IsClass: true, IsAbstract: false } && typeof(IScopeClient).IsAssignableFrom(type))];

        Assert.NotEmpty(connections);
        Assert.All(connections, type => Assert.All(
            type.GetInterfaceMap(typeof(IScopeClient)).TargetMethods.Where(method => method.Name.EndsWith(nameof(IScopeClient.QueryBinaryBlockAsync), StringComparison.Ordinal)),
            method => Assert.False(method.DeclaringType == typeof(IScopeClient), $"{type.Name}: {method}")));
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

    // A BMP of `width` x `height` with 24 bits a pixel, its file size said as `declared` where one is given - rows padded to 4 bytes.
    private static byte[] Bmp(int width, int height, int? declared = null, int compression = 0)
    {
        int rows = Math.Abs(height) * (((width * 24) + 31) / 32 * 4);
        var bytes = new byte[54 + rows];
        bytes[0] = (byte)'B';
        bytes[1] = (byte)'M';
        BitConverter.GetBytes(declared ?? bytes.Length).CopyTo(bytes, 2);
        BitConverter.GetBytes(54).CopyTo(bytes, 10);
        BitConverter.GetBytes(40).CopyTo(bytes, 14);
        BitConverter.GetBytes(width).CopyTo(bytes, 18);
        BitConverter.GetBytes(height).CopyTo(bytes, 22);
        BitConverter.GetBytes((short)1).CopyTo(bytes, 26);
        BitConverter.GetBytes((short)24).CopyTo(bytes, 28);
        BitConverter.GetBytes(compression).CopyTo(bytes, 30);

        // Pixels that hold every byte a line's end or a block's start is told by.
        for (int i = 54; i < bytes.Length; i++)
        {
            bytes[i] = (i % 4) switch { 0 => (byte)'#', 1 => (byte)'\n', 2 => (byte)'9', _ => (byte)'\r' };
        }

        return bytes;
    }

    // What `stream` has left.
    private static byte[] Rest(MemoryStream stream) => stream.ToArray()[(int)stream.Position..];

    // ###########################################################################################
    // *** A PICTURE OF THE SCREEN SENT WITH NO BLOCK ROUND IT (second opinion on the commands, 2026-12-23). *** Every Siglent answers its
    // screen as the picture file itself - "SCDP" a BMP, ":PRINt? PNG" a PNG; their programming guides' own examples write the answer
    // straight to a file - which was refused as no block, so none of the 20 published Siglents could capture its screen. The picture's
    // own numbers say where it ends: the answer after it is the next question's.
    // ###########################################################################################
    [Theory]
    [InlineData(5, 3)]
    [InlineData(8, -2)]
    public async Task A_bmp_with_no_block_round_it_is_read_to_its_end(int width, int height)
    {
        byte[] picture = Bmp(width, height);
        using var stream = new MemoryStream([.. picture, (byte)'\n', (byte)'1']);

        Assert.Equal(picture, await ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));
        Assert.Equal("\n1", Encoding.ASCII.GetString(Rest(stream)));
    }

    // Uncompressed, its rows say its length - whatever its file size field holds, which not every device fills in.
    [Theory]
    [InlineData(0)]
    [InlineData(1_000_000)]
    public async Task A_bmp_is_as_long_as_its_rows_whatever_its_size_field_says(int declared)
    {
        byte[] picture = Bmp(5, 3, declared);
        using var stream = new MemoryStream([.. picture, (byte)'\n']);

        Assert.Equal(picture, await ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));
    }

    [Fact]
    public async Task A_png_with_no_block_round_it_is_read_to_its_end()
    {
        byte[] picture = TestPng.Rgb(6, 4);
        using var stream = new MemoryStream([.. picture, (byte)'\n', (byte)'1']);

        Assert.Equal(picture, await ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));
        Assert.Equal("\n1", Encoding.ASCII.GetString(Rest(stream)));
    }

    // Security, as a block's own length: a size the picture says of itself is not set aside before it is known to be one CRT reads.
    [Fact]
    public async Task A_bare_picture_longer_than_any_oscilloscope_sends_is_refused_before_it_is_read()
    {
        byte[] bmp = Bmp(5, 3);
        BitConverter.GetBytes(60_000).CopyTo(bmp, 18);
        BitConverter.GetBytes(60_000).CopyTo(bmp, 22);
        byte[] png = [0x89, (byte)'P', (byte)'N', (byte)'G', 13, 10, 26, 10, 0x7F, 0xFF, 0xFF, 0xFF, (byte)'I', (byte)'D', (byte)'A', (byte)'T', 1, 2, 3];

        foreach (byte[] picture in new[] { bmp, png })
        {
            using var stream = new MemoryStream(picture);

            var refused = await Assert.ThrowsAsync<InvalidOperationException>(
                () => ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));

            Assert.Contains("more than", refused.Message, StringComparison.Ordinal);
        }
    }

    // A picture whose own numbers cannot be true - no width, rows that count below nothing, pixels before its header's end - is none.
    [Theory]
    [InlineData(18, 0)]
    [InlineData(18, -5)]
    [InlineData(22, 0)]
    [InlineData(22, int.MinValue)]
    [InlineData(10, 20)]
    [InlineData(10, -1)]
    public async Task A_bmp_of_impossible_numbers_is_refused(int at, int value)
    {
        byte[] picture = Bmp(5, 3);
        BitConverter.GetBytes(value).CopyTo(picture, at);
        using var stream = new MemoryStream(picture);

        await Assert.ThrowsAsync<InvalidOperationException>(() => ScopeScpiClient.ReadBinaryBlockAsync(stream, CancellationToken.None));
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
