using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Data;

// The addresses must be the ones the desktop CRT's DataTreeLayout publishes under - a
// different one is a file this app never finds.
public sealed class DataTreeTests
{
    private const string Sha = "829d81899b3c18fb71d4e82206c2d80a7c1d6090726683bfde542ffee883ca07";

    [Fact]
    public void A_stored_file_is_under_its_checksum_with_the_extension_lower_cased()
    {
        Assert.Equal($"Files/82/{DataTreeTests.Sha}.png", DataTree.StoredFilePath(DataTreeTests.Sha, "Board Layout 250407 NTSC.PNG"));
    }

    [Theory]
    [InlineData("Datasheets/7406.PDF", ".pdf")]
    [InlineData("KiCad data/c64.kicad_sch", ".kicad_sch")]
    [InlineData("README", "")]
    [InlineData("archive.tar-gz", "")]
    [InlineData("name.abcdefghijklmnopq", "")]
    [InlineData("name.abcdefghijklmnop", ".abcdefghijklmnop")]
    // Each end of each range, and the shortest extension: one character after the dot.
    [InlineData("name.a", ".a")]
    [InlineData("name.z", ".z")]
    [InlineData("name.0", ".0")]
    [InlineData("name.9", ".9")]
    [InlineData("name._", "._")]
    [InlineData("name.", "")]
    public void An_extension_that_is_not_plain_letters_digits_and_underscore_is_left_off(string name, string expected)
    {
        Assert.Equal(expected, DataTree.StoredExtension(name));
    }

    [Theory]
    [InlineData("../../../etc/passwd")]
    [InlineData("829D81899B3C18FB71D4E82206C2D80A7C1D6090726683BFDE542FFEE883CA07")]
    [InlineData("829d")]
    public void Anything_but_a_lower_case_checksum_is_refused_as_a_stored_file(string sha256)
    {
        InvalidDataException refused = Assert.Throws<InvalidDataException>(() => DataTree.StoredFilePath(sha256, "x.png"));

        Assert.Equal($"[{sha256}] is not a lower-case SHA-256.", refused.Message);
    }

    [Fact]
    public void A_board_file_is_board_json_in_the_board_folder()
    {
        Assert.Equal("Commodore/C64/250407/board.json", DataTree.BoardFilePath(" /Commodore/C64/250407/ "));
    }

    [Fact]
    public void Each_part_of_an_address_is_escaped()
    {
        Uri address = DataTree.AddressOf(DataTree.LiveRoot, DataTree.BoardFilePath("ZX Spectrum/Spectrum 16K-48K/Issue 4B"));

        Assert.Equal(
            "https://classic-repair-toolbox.dk/app-data-v4/Data/ZX%20Spectrum/Spectrum%2016K-48K/Issue%204B/board.json",
            address.AbsoluteUri);
    }
}
