using System.Globalization;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// A size in words - 812 bytes, 42.1 KB, 145.3 MB: 1024-based, one decimal, the same in every
// locale. The desktop CRT's Handlers/Maintainer/FileSizeWording.Format, so both apps say a size
// the same way; when it changes, this changes with it.
// ###########################################################################################
public static class FileSizeWording
{
    public static string Format(long bytes)
    {
        if (bytes < 1024)
            return bytes == 1 ? "1 byte" : $"{bytes.ToString(CultureInfo.InvariantCulture)} bytes";

        double kb = bytes / 1024.0;

        if (kb < 1024)
            return $"{kb.ToString("0.0", CultureInfo.InvariantCulture)} KB";

        return $"{(kb / 1024.0).ToString("0.0", CultureInfo.InvariantCulture)} MB";
    }
}
