using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Data;

// ###########################################################################################
// THE START SCREEN IN THE APP'S OWN THEME (owner request, 2026-12-17: "I want the initial start
// screen to follow whatever setting is in CRT"). iOS draws the launch screen (the iOS app's
// LaunchScreen.xib) before any of the app's code runs, so by itself it follows the phone's own
// light or dark mode - but it draws it from pictures it keeps in the app's own folder, a light
// and a dark one for each size the app's window can have (Library/SplashBoard/Snapshots/<bundle
// id> - {DEFAULT GROUP}), and shows the one for the phone's mode. With the app's theme Light or
// Dark, that theme's picture is put in both places; with System, each its own again. Apple
// documents none of this (seen in iOS 26's simulator, 2026-12-17): when the folder looks any
// other way - not one light and one dark picture of each size, a picture that does not read, a
// kept copy gone - nothing is touched, and the start screen follows the phone's mode as before.
//
// The pictures are Apple's KTX: "AAPL", then chunks of length, tag and data. HEAD holds the
// size; the picture is ASTC 4x4 blocks, plain in an "astc" chunk (after 4 bytes) on a phone,
// LZFSE-packed in an "LZFS" chunk (after 4 bytes) in the simulator - which the iOS app unpacks
// (Unpack). The first block, the top left corner, is a flat colour - a "void extent" block, FC
// FD and six FF, then R, G, B and A as 16-bit numbers: the screen's background, iOS's own white
// or black (LaunchScreen.xib's systemBackgroundColor).
//
// Each picture as iOS drew it is kept, packed, beside the settings (Kept), with a list of which
// is which, so System can put them back. A picture matching none kept is iOS's own, drawn anew
// (after an update, say), and taken as it is.
// ###########################################################################################
public sealed class LaunchPictures(string pictures, string kept, LaunchPictures.Unpack lzfse)
{
    // The first count bytes LZFSE-packed data unpacks to; null when it does not unpack.
    public delegate byte[]? Unpack(byte[] packed, int count);

    // The list of kept pictures: a line each, "dark|light <width> <height> <SHA-256> <file name>".
    private const string ListName = "pictures.txt";

    public void Follow(string theme)
    {
        if (!Directory.Exists(pictures))
            return;

        string[] files = Directory.GetFiles(pictures, "*.ktx");

        if (files.Length == 0)
            return;

        Dictionary<string, Picture> known = this.LoadList();
        var found = new List<Picture>();

        foreach (string file in files)
        {
            byte[] bytes = File.ReadAllBytes(file);
            string name = Path.GetFileName(file);
            string hash = Convert.ToHexString(SHA256.HashData(bytes));

            // As iOS drew it, or a picture this put there: what the place is, as kept.
            if (known.TryGetValue(name, out Picture? place) && known.Values.Any(picture => picture.Hash == hash))
            {
                found.Add(place with { Now = hash });
                continue;
            }

            // iOS's own, drawn anew.
            if (LaunchPictures.Read(bytes, lzfse) is not { } read)
                return;

            found.Add(new Picture(name, read.Dark, read.Width, read.Height, hash, hash, bytes));
        }

        // A size with one picture so far waits for the other: after an install iOS draws them one
        // after another, over a few seconds (seen in the simulator, 2026-12-17). More than two of a
        // size, or two alike, is not as expected.
        var sizes = found.GroupBy(picture => (picture.Width, picture.Height)).ToList();

        if (sizes.Any(size => size.Count() > 2 || (size.Count() == 2 && size.Count(picture => picture.Dark) != 1)))
            return;

        // Kept first, so a light picture made dark can always be put back.
        this.Keep(found, known);

        string chosen = AppTheme.Normalize(theme);

        foreach (var size in sizes.Where(size => size.Count() == 2))
        {
            Picture light = size.Single(picture => !picture.Dark);
            Picture dark = size.Single(picture => picture.Dark);

            if (this.Drawn(light) is not { } lightDrawn || this.Drawn(dark) is not { } darkDrawn)
                return;

            this.Put(light, chosen == AppTheme.Dark ? darkDrawn : lightDrawn);
            this.Put(dark, chosen == AppTheme.Light ? lightDrawn : darkDrawn);
        }
    }

    // A picture's size, and whether its top left corner is dark; null when it is not such a
    // picture as expected.
    internal static (int Width, int Height, bool Dark)? Read(byte[] ktx, Unpack lzfse)
    {
        if (ktx.Length < 8 || !ktx.AsSpan(0, 8).SequenceEqual("AAPL\r\n\u001a\n"u8))
            return null;

        int width = 0;
        int height = 0;
        byte[]? corner = null;

        for (int at = 8; at + 8 <= ktx.Length;)
        {
            int length = BinaryPrimitives.ReadInt32LittleEndian(ktx.AsSpan(at));

            if (length < 0 || length > ktx.Length - at - 8)
                return null;

            ReadOnlySpan<byte> tag = ktx.AsSpan(at + 4, 4);
            ReadOnlySpan<byte> data = ktx.AsSpan(at + 8, length);

            if (tag.SequenceEqual("HEAD"u8) && length >= 32)
            {
                width = BinaryPrimitives.ReadInt32LittleEndian(data[24..]);
                height = BinaryPrimitives.ReadInt32LittleEndian(data[28..]);
            }
            else if (tag.SequenceEqual("astc"u8) && length >= 20)
            {
                corner = data.Slice(4, 16).ToArray();
            }
            else if (tag.SequenceEqual("LZFS"u8) && length > 4)
            {
                corner = lzfse(data[4..].ToArray(), 16);
            }
            else if (tag.SequenceEqual("END "u8))
            {
                break;
            }

            at += 8 + length;
        }

        if (width <= 0 || height <= 0 || corner is not { Length: 16 } || corner[0] != 0xFC || corner[1] != 0xFD || corner.AsSpan(2, 6).ContainsAnyExcept((byte)0xFF))
            return null;

        int red = BinaryPrimitives.ReadUInt16LittleEndian(corner.AsSpan(8));
        int green = BinaryPrimitives.ReadUInt16LittleEndian(corner.AsSpan(10));
        int blue = BinaryPrimitives.ReadUInt16LittleEndian(corner.AsSpan(12));

        return (width, height, red + green + blue < 3 * 0x8000);
    }

    private Dictionary<string, Picture> LoadList()
    {
        var list = new Dictionary<string, Picture>(StringComparer.Ordinal);
        string path = Path.Combine(kept, LaunchPictures.ListName);

        if (!File.Exists(path))
            return list;

        foreach (string line in File.ReadAllLines(path))
        {
            string[] parts = line.Split(' ', 5);

            if (parts.Length == 5 && int.TryParse(parts[1], out int width) && int.TryParse(parts[2], out int height))
                list[parts[4]] = new Picture(parts[4], parts[0] == "dark", width, height, parts[3], parts[3], null);
        }

        return list;
    }

    // Each picture iOS drew new is kept, and those it no longer has go - but for a place taken away
    // while the other of its size is still there: iOS drawing it anew, most likely, and the other
    // may hold its picture, put there for the theme. Its copy and its line stay, so that picture is
    // still known once iOS has drawn the place again, and can be put back; otherwise it would read
    // as a second of its kind in that size, and the folder be left alone from then on.
    private void Keep(List<Picture> found, Dictionary<string, Picture> known)
    {
        Directory.CreateDirectory(kept);

        var counts = found.CountBy(picture => (picture.Width, picture.Height)).ToDictionary();
        var names = found.Select(picture => picture.Name).ToHashSet(StringComparer.Ordinal);
        List<Picture> listed =
        [
            .. found,
            .. known.Values.Where(picture => !names.Contains(picture.Name) && counts.GetValueOrDefault((picture.Width, picture.Height)) == 1),
        ];

        foreach (Picture picture in found)
        {
            if (picture.Drawn is not { } drawn)
                continue;

            string packed = Path.Combine(kept, picture.Name + ".gz");
            string writing = packed + ".writing";

            using (var file = File.Create(writing))
            using (var gzip = new GZipStream(file, CompressionLevel.Fastest))
                gzip.Write(drawn);

            File.Move(writing, packed, overwrite: true);
        }

        var packedNames = listed.Select(picture => picture.Name + ".gz").ToHashSet(StringComparer.Ordinal);

        foreach (string file in Directory.GetFiles(kept, "*.gz").Where(file => !packedNames.Contains(Path.GetFileName(file))))
            File.Delete(file);

        string list = Path.Combine(kept, LaunchPictures.ListName);
        File.WriteAllLines(list + ".writing", listed.Select(picture => $"{(picture.Dark ? "dark" : "light")} {picture.Width} {picture.Height} {picture.Hash} {picture.Name}"));
        File.Move(list + ".writing", list, overwrite: true);
    }

    // The picture as iOS drew it: found just now, or kept - null when the kept copy is gone or
    // is not what was kept.
    private byte[]? Drawn(Picture picture)
    {
        if (picture.Drawn is { } drawn)
            return drawn;

        string packed = Path.Combine(kept, picture.Name + ".gz");

        if (!File.Exists(packed))
            return null;

        using var unpacked = new MemoryStream();

        using (var file = File.OpenRead(packed))
        using (var gzip = new GZipStream(file, CompressionMode.Decompress))
            gzip.CopyTo(unpacked);

        byte[] bytes = unpacked.ToArray();

        return Convert.ToHexString(SHA256.HashData(bytes)) == picture.Hash ? bytes : null;
    }

    // Written beside the kept copies and moved into place whole, so iOS never meets half a picture.
    // Not over a picture iOS drew there since it was read (Follow runs as the app goes to the
    // background, when iOS may draw): that one stays, for the next Follow to keep as iOS's own.
    private void Put(Picture place, byte[] picture)
    {
        if (Convert.ToHexString(SHA256.HashData(picture)) == place.Now)
            return;

        string path = Path.Combine(pictures, place.Name);

        if (!File.Exists(path) || Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))) != place.Now)
            return;

        string writing = Path.Combine(kept, place.Name + ".writing");
        File.WriteAllBytes(writing, picture);
        File.Move(writing, path, overwrite: true);
    }

    // A place for a picture: its file, whether it is the dark one, its size, the picture iOS drew
    // there (its SHA-256, and its bytes when found just now) and what is there now.
    private sealed record Picture(string Name, bool Dark, int Width, int Height, string Hash, string Now, byte[]? Drawn);
}
