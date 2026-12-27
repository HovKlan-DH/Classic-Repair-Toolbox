using System.Buffers.Binary;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Data;

// The start screen in the app's own theme: iOS's pictures of it, a light and a dark one for each
// size, put in each other's places as the theme says - and left alone when anything is not as
// expected. The pictures here are made as iOS makes them (Apple's KTX: a flat colour in the top
// left corner's ASTC block), plain as on a phone or packed as in the simulator.
public sealed class LaunchPicturesTests : IDisposable
{
    private const string UprightLight = "EA52666F@3x.ktx";
    private const string UprightDark = "83BAD283@3x.ktx";
    private const string SidewaysLight = "AF0FDF06@3x.ktx";
    private const string SidewaysDark = "B948243F@3x.ktx";

    private readonly TempFolder folder = new();

    private string Pictures => Path.Combine(this.folder.Path, "Snapshots");

    private string Kept => Path.Combine(this.folder.Path, "launch-screen");

    public void Dispose() => this.folder.Dispose();

    [Fact]
    public void A_pictures_size_and_corner_read_plain_as_on_a_phone_and_packed_as_in_the_simulator()
    {
        Assert.Equal((1080, 2340, true), LaunchPictures.Read(LaunchPicturesTests.Ktx(1080, 2340, dark: true), LaunchPicturesTests.Unpack));
        Assert.Equal((2340, 1080, false), LaunchPictures.Read(LaunchPicturesTests.Ktx(2340, 1080, dark: false), LaunchPicturesTests.Unpack));
        Assert.Equal((1320, 2868, true), LaunchPictures.Read(LaunchPicturesTests.Ktx(1320, 2868, dark: true, packed: true), LaunchPicturesTests.Unpack));
        Assert.Equal((1320, 2868, false), LaunchPictures.Read(LaunchPicturesTests.Ktx(1320, 2868, dark: false, packed: true), LaunchPicturesTests.Unpack));

        // iOS's grey, not quite black or white, by its brightness.
        Assert.Equal((10, 10, true), LaunchPictures.Read(LaunchPicturesTests.Ktx(10, 10, colour: 0x1C00), LaunchPicturesTests.Unpack));
        Assert.Equal((10, 10, false), LaunchPictures.Read(LaunchPicturesTests.Ktx(10, 10, colour: 0xF200), LaunchPicturesTests.Unpack));
    }

    [Fact]
    public void Anything_else_does_not_read()
    {
        byte[] picture = LaunchPicturesTests.Ktx(1080, 2340, dark: true);

        // Not Apple's KTX.
        byte[] other = (byte[])picture.Clone();
        other[0] = (byte)'X';
        Assert.Null(LaunchPictures.Read(other, LaunchPicturesTests.Unpack));

        // The corner not a flat colour.
        Assert.Null(LaunchPictures.Read(LaunchPicturesTests.Ktx(1080, 2340, dark: true, flat: false), LaunchPicturesTests.Unpack));

        // No size.
        Assert.Null(LaunchPictures.Read(LaunchPicturesTests.Ktx(0, 2340, dark: true), LaunchPicturesTests.Unpack));

        // Cut short: a chunk longer than the file.
        Assert.Null(LaunchPictures.Read(picture[..^30], LaunchPicturesTests.Unpack));

        // Packed data that does not unpack.
        Assert.Null(LaunchPictures.Read(LaunchPicturesTests.Ktx(1320, 2868, dark: true, packed: true), (_, _) => null));
    }

    [Fact]
    public void Dark_puts_the_dark_pictures_in_the_light_places_and_System_puts_them_back()
    {
        Dictionary<string, byte[]> drawn = this.Draw();

        this.Follow(AppTheme.Dark);

        Assert.Equal(drawn[UprightDark], this.Now(UprightLight));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysLight));
        Assert.Equal(drawn[UprightDark], this.Now(UprightDark));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysDark));

        this.Follow(AppTheme.System);

        foreach ((string name, byte[] picture) in drawn)
            Assert.Equal(picture, this.Now(name));
    }

    [Fact]
    public void Light_puts_the_light_pictures_in_the_dark_places_and_a_change_of_mind_follows()
    {
        Dictionary<string, byte[]> drawn = this.Draw();

        this.Follow(AppTheme.Light);

        Assert.Equal(drawn[UprightLight], this.Now(UprightDark));
        Assert.Equal(drawn[SidewaysLight], this.Now(SidewaysDark));
        Assert.Equal(drawn[UprightLight], this.Now(UprightLight));

        // Straight from Light to Dark: the light places get the dark pictures, kept since.
        this.Follow(AppTheme.Dark);

        Assert.Equal(drawn[UprightDark], this.Now(UprightLight));
        Assert.Equal(drawn[UprightDark], this.Now(UprightDark));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysLight));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysDark));
    }

    // The kept copies are packed: a phone's picture is about 3 MB, almost all one colour.
    [Fact]
    public void What_iOS_drew_is_kept_packed_beside_the_settings_and_only_while_iOS_has_it()
    {
        this.Draw(filler: 3_000_000);

        this.Follow(AppTheme.System);

        Assert.Equal(
            new[] { UprightLight, UprightDark, SidewaysLight, SidewaysDark }.Select(name => name + ".gz").Order(),
            Directory.GetFiles(this.Kept, "*.gz").Select(Path.GetFileName).Order());
        Assert.All(Directory.GetFiles(this.Kept, "*.gz"), file => Assert.True(new FileInfo(file).Length < 100_000, $"{file}: {new FileInfo(file).Length} bytes"));
        Assert.Empty(Directory.GetFiles(this.Kept, "*.writing"));

        // iOS draws them anew under other names (after an update, say): the old copies go.
        Directory.Delete(this.Pictures, recursive: true);
        Dictionary<string, byte[]> again = this.Draw(names: ["N1@3x.ktx", "N2@3x.ktx", "N3@3x.ktx", "N4@3x.ktx"], variant: 7);

        this.Follow(AppTheme.Dark);

        Assert.Equal(["N1@3x.ktx.gz", "N2@3x.ktx.gz", "N3@3x.ktx.gz", "N4@3x.ktx.gz"], Directory.GetFiles(this.Kept, "*.gz").Select(Path.GetFileName).Order());
        Assert.Equal(again["N2@3x.ktx"], this.Now("N1@3x.ktx"));
    }

    // iOS drawing one place anew while the app had put the other's picture there: what iOS drew
    // is taken as it is, and the theme follows on it.
    [Fact]
    public void A_picture_iOS_draws_anew_is_taken_as_iOSs_own()
    {
        Dictionary<string, byte[]> drawn = this.Draw();
        this.Follow(AppTheme.Dark);

        byte[] newDark = LaunchPicturesTests.Ktx(1320, 2868, dark: true, variant: 9);
        File.WriteAllBytes(Path.Combine(this.Pictures, UprightDark), newDark);

        this.Follow(AppTheme.Dark);
        Assert.Equal(newDark, this.Now(UprightLight));

        this.Follow(AppTheme.System);
        Assert.Equal(drawn[UprightLight], this.Now(UprightLight));
        Assert.Equal(newDark, this.Now(UprightDark));
    }

    // iOS taking a place away to draw it anew while the light place beside it holds its dark
    // picture: the place's kept copy and its line stay while the other of its size is there, so
    // that dark picture is still known when iOS has drawn the place again, and System puts the
    // light one back. Before, both went, the dark picture in the light place read as a second dark
    // one of that size, and every later Follow left the folder alone - the start screen dark for
    // good.
    [Fact]
    public void A_place_iOS_draws_anew_while_the_other_holds_its_picture_can_still_be_put_back()
    {
        Dictionary<string, byte[]> drawn = this.Draw();
        this.Follow(AppTheme.Dark);

        File.Delete(Path.Combine(this.Pictures, UprightDark));
        this.Follow(AppTheme.Dark);

        byte[] newDark = LaunchPicturesTests.Ktx(1320, 2868, dark: true, variant: 9);
        File.WriteAllBytes(Path.Combine(this.Pictures, UprightDark), newDark);
        this.Follow(AppTheme.System);

        Assert.Equal(drawn[UprightLight], this.Now(UprightLight));
        Assert.Equal(newDark, this.Now(UprightDark));
        Assert.Equal(drawn[SidewaysLight], this.Now(SidewaysLight));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysDark));
    }

    // iOS drawing a place anew while the theme is being followed (as the app goes to the
    // background, when iOS may draw): what iOS drew is left as it is, not overwritten with the
    // other picture, and the next Follow takes it as iOS's own.
    [Fact]
    public void A_picture_iOS_draws_while_the_theme_is_followed_is_not_overwritten()
    {
        Directory.CreateDirectory(this.Pictures);
        var drawn = new Dictionary<string, byte[]>
        {
            [UprightLight] = LaunchPicturesTests.Ktx(1320, 2868, dark: false, packed: true),
            [UprightDark] = LaunchPicturesTests.Ktx(1320, 2868, dark: true, packed: true),
            [SidewaysLight] = LaunchPicturesTests.Ktx(2868, 1320, dark: false, packed: true),
            [SidewaysDark] = LaunchPicturesTests.Ktx(2868, 1320, dark: true, packed: true),
        };

        foreach ((string name, byte[] picture) in drawn)
            File.WriteAllBytes(Path.Combine(this.Pictures, name), picture);

        // Every picture packed, so each is unpacked right after it is read: at the last, all are
        // read and none is put in place yet - when iOS draws the upright light one anew.
        byte[] newLight = LaunchPicturesTests.Ktx(1320, 2868, dark: false, variant: 5);
        int unpacked = 0;

        byte[]? DrawsAnew(byte[] packed, int count)
        {
            if (++unpacked == drawn.Count)
                File.WriteAllBytes(Path.Combine(this.Pictures, UprightLight), newLight);

            return LaunchPicturesTests.Unpack(packed, count);
        }

        new LaunchPictures(this.Pictures, this.Kept, DrawsAnew).Follow(AppTheme.Dark);

        Assert.Equal(drawn.Count, unpacked);
        Assert.Equal(newLight, this.Now(UprightLight));
        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysLight));

        this.Follow(AppTheme.Dark);
        Assert.Equal(drawn[UprightDark], this.Now(UprightLight));

        this.Follow(AppTheme.System);
        Assert.Equal(newLight, this.Now(UprightLight));
        Assert.Equal(drawn[SidewaysLight], this.Now(SidewaysLight));
    }

    // After an install iOS draws the pictures one after another: a size with one so far waits
    // for the other, and the rest follow the theme meanwhile.
    [Fact]
    public void A_size_with_one_picture_so_far_waits_for_the_other()
    {
        Dictionary<string, byte[]> drawn = this.Draw();
        File.Delete(Path.Combine(this.Pictures, SidewaysDark));

        this.Follow(AppTheme.Dark);

        Assert.Equal(drawn[UprightDark], this.Now(UprightLight));
        Assert.Equal(drawn[SidewaysLight], this.Now(SidewaysLight));

        File.WriteAllBytes(Path.Combine(this.Pictures, SidewaysDark), drawn[SidewaysDark]);
        this.Follow(AppTheme.Dark);

        Assert.Equal(drawn[SidewaysDark], this.Now(SidewaysLight));

        this.Follow(AppTheme.System);

        foreach ((string name, byte[] picture) in drawn)
            Assert.Equal(picture, this.Now(name));
    }

    // Apple documents none of it: a folder that looks any other way is left as it is.
    [Theory]
    [InlineData("three of a size")]
    [InlineData("two light of a size")]
    [InlineData("one that does not read")]
    public void A_folder_not_as_expected_is_left_alone(string how)
    {
        Dictionary<string, byte[]> drawn = this.Draw();

        switch (how)
        {
            case "three of a size":
                File.WriteAllBytes(Path.Combine(this.Pictures, "EXTRA@3x.ktx"), LaunchPicturesTests.Ktx(1320, 2868, dark: true, variant: 3));
                break;
            case "two light of a size":
                File.WriteAllBytes(Path.Combine(this.Pictures, UprightDark), LaunchPicturesTests.Ktx(1320, 2868, dark: false, variant: 3));
                drawn[UprightDark] = this.Now(UprightDark);
                break;
            case "one that does not read":
                File.WriteAllBytes(Path.Combine(this.Pictures, UprightDark), [1, 2, 3]);
                drawn[UprightDark] = [1, 2, 3];
                break;
        }

        this.Follow(AppTheme.Dark);

        foreach ((string name, byte[] picture) in drawn)
            Assert.Equal(picture, this.Now(name));
    }

    // A kept copy gone (or changed) while a light place holds the dark picture: that place cannot
    // be put back, and nothing is written in its stead.
    [Fact]
    public void A_kept_copy_gone_leaves_its_place_as_it_is()
    {
        Dictionary<string, byte[]> drawn = this.Draw();
        this.Follow(AppTheme.Dark);

        File.Delete(Path.Combine(this.Kept, UprightLight + ".gz"));
        this.Follow(AppTheme.System);

        Assert.Equal(drawn[UprightDark], this.Now(UprightLight));
        Assert.Equal(drawn[UprightDark], this.Now(UprightDark));
    }

    [Fact]
    public void No_pictures_yet_does_nothing()
    {
        this.Follow(AppTheme.Dark);

        Assert.False(Directory.Exists(this.Kept));
    }

    private void Follow(string theme) => new LaunchPictures(this.Pictures, this.Kept, LaunchPicturesTests.Unpack).Follow(theme);

    private byte[] Now(string name) => File.ReadAllBytes(Path.Combine(this.Pictures, name));

    // iOS's four: light and dark, upright and sideways.
    private Dictionary<string, byte[]> Draw(string[]? names = null, int variant = 0, int filler = 64)
    {
        names ??= [UprightLight, UprightDark, SidewaysLight, SidewaysDark];
        Directory.CreateDirectory(this.Pictures);
        var drawn = new Dictionary<string, byte[]>
        {
            [names[0]] = LaunchPicturesTests.Ktx(1320, 2868, dark: false, variant: variant, filler: filler),
            [names[1]] = LaunchPicturesTests.Ktx(1320, 2868, dark: true, variant: variant, filler: filler, packed: true),
            [names[2]] = LaunchPicturesTests.Ktx(2868, 1320, dark: false, variant: variant, filler: filler, packed: true),
            [names[3]] = LaunchPicturesTests.Ktx(2868, 1320, dark: true, variant: variant, filler: filler),
        };

        foreach ((string name, byte[] picture) in drawn)
            File.WriteAllBytes(Path.Combine(this.Pictures, name), picture);

        return drawn;
    }

    // Packed, here, is "PACK" before the plain blocks - the real LZFSE is the iOS app's to unpack.
    private static byte[]? Unpack(byte[] packed, int count) =>
        packed.Length >= 4 + count && packed.AsSpan(0, 4).SequenceEqual("PACK"u8) ? packed[4..(4 + count)] : null;

    // Apple's KTX: "AAPL", HEAD with the size at 24 and 28, FILL, the blocks - plain after 4 bytes
    // in "astc", or packed after 4 in "LZFS" - and END. The first block a flat colour (or not),
    // then filler that differs with the variant, as two drawings of one picture may.
    private static byte[] Ktx(
        int width, int height, bool dark = false, int? colour = null, int variant = 0, bool flat = true, bool packed = false, int filler = 64)
    {
        ushort value = (ushort)(colour ?? (dark ? 0x0000 : 0xFFFF));
        var corner = new byte[16];
        corner[0] = 0xFC;
        corner[1] = flat ? (byte)0xFD : (byte)0x13;
        corner.AsSpan(2, 6).Fill(0xFF);

        for (int channel = 0; channel < 3; channel++)
            BinaryPrimitives.WriteUInt16LittleEndian(corner.AsSpan(8 + (2 * channel)), value);

        BinaryPrimitives.WriteUInt16LittleEndian(corner.AsSpan(14), 0xFFFF);

        byte[] blocks = [.. corner, .. Enumerable.Repeat((byte)variant, filler)];
        var head = new byte[84];
        BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(24), width);
        BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(28), height);

        using var ktx = new MemoryStream();
        ktx.Write("AAPL\r\n\u001a\n"u8);
        LaunchPicturesTests.Chunk(ktx, "HEAD", head);
        LaunchPicturesTests.Chunk(ktx, "FILL", new byte[16]);
        LaunchPicturesTests.Chunk(ktx, packed ? "LZFS" : "astc", packed ? [0, 0, 0, 0, .. "PACK"u8, .. blocks] : [0x10, 0, 0x2D, 0, .. blocks]);
        LaunchPicturesTests.Chunk(ktx, "END ", []);

        return ktx.ToArray();
    }

    private static void Chunk(MemoryStream ktx, string tag, byte[] data)
    {
        Span<byte> length = stackalloc byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(length, data.Length);
        ktx.Write(length);
        ktx.Write(System.Text.Encoding.ASCII.GetBytes(tag));
        ktx.Write(data);
    }
}
