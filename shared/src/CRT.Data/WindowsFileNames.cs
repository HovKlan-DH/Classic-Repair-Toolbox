using System;
using System.Collections.Generic;
using System.Text;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // What Windows will not take as a file or folder name - the ONE rule (code review loop,
    // 2026-12-17: a submitted path, a new board's names and a picked file's name each kept a list of
    // their own, and the submission's let "KiCad data/AUX.old.kicad_sch" and "power|io.kicad_sch"
    // through, to be published, and every Windows CRT then failed to copy the board's KiCad data).
    //
    // Checked on every platform: the server on Linux creates such a file happily, and every Windows
    // CRT syncing the tree then cannot.
    //
    // THE CHARACTERS are Windows' own: \ / : * ? " < > | - control characters are refused beside them
    // by every caller.
    //
    // THE DEVICES, as Microsoft's "Naming Files, Paths, and Namespaces" lists them: CON, PRN, AUX,
    // NUL, COM1 to COM9 and LPT1 to LPT9 - and COM and LPT followed by a superscript one, two or three
    // (U+00B9, U+00B2, U+00B3), which "Windows recognizes ... as digits" - "followed immediately by
    // an extension" too: "NUL.txt and NUL.tar.gz are both equivalent to NUL". So a name is judged by
    // what stands before its FIRST dot, trailing spaces left out as Windows leaves them out
    // ("CON .png" is the console too), in any capitals. CONIN$ and CONOUT$, the console's input and
    // output, are Python's ntpath.isreserved's too, which judges a name the very same way. COM0 and
    // LPT0 are neither's, and are not refused (both read again 2026-12-17: the page, as updated
    // 2025-04-11, lists COM1 to COM9 and LPT1 to LPT9 alone, and Python 3.14's list the same).
    // ###########################################################################################
    internal static class WindowsFileNames
    {
        // Windows' characters no name may hold. "/" and "\" are separators to it; a caller reading a
        // path splits on "/" first.
        public const string ForbiddenCharacters = "\\/:*?\"<>|";

        private static readonly HashSet<string> Devices = new(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "COM\u00B9", "COM\u00B2", "COM\u00B3",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
            "LPT\u00B9", "LPT\u00B2", "LPT\u00B3",
        };

        // ###########################################################################################
        // Is this ONE name - a file's or a folder's, no "/" in it - a device's on Windows? `device` is
        // the part that makes it one, as the name spells it ("AUX" of "AUX.old.kicad_sch"), so a
        // refusal can say what is wrong with a name that is more than the device.
        // ###########################################################################################
        public static bool IsDevice(string? name, out string device)
        {
            device = string.Empty;

            if (string.IsNullOrEmpty(name))
                return false;

            int dot = name.IndexOf('.', StringComparison.Ordinal);
            string stem = (dot < 0 ? name : name.Substring(0, dot)).TrimEnd(' ');

            if (!WindowsFileNames.Devices.Contains(stem))
                return false;

            device = stem;
            return true;
        }

        public static bool IsDevice(string? name) => WindowsFileNames.IsDevice(name, out _);

        // The first character of `name` Windows forbids in a name, or null when there is none.
        public static char? ForbiddenCharacterIn(string? name)
        {
            if (string.IsNullOrEmpty(name))
                return null;

            int at = name.AsSpan().IndexOfAny(WindowsFileNames.ForbiddenCharacters);
            return at < 0 ? null : name[at];
        }

        // ###########################################################################################
        // ONE name as Windows can keep it: every character it forbids, and every control character,
        // made "_", and a device's name given a "_" before it ("_CON.png"). Nothing else changes - a
        // name that was fine is the very same string - so "." and ".." stay what they are, for the
        // caller's own containment rule to refuse.
        // ###########################################################################################
        public static string Portable(string name)
        {
            string portable = WindowsFileNames.WithoutForbiddenCharacters(name);

            return WindowsFileNames.IsDevice(portable) ? "_" + portable : portable;
        }

        // `text` with every character Windows forbids in a name, and every control character, made "_" -
        // and nothing else changed. For a part of a name, before it is trimmed and judged whole.
        public static string WithoutForbiddenCharacters(string text)
        {
            ArgumentNullException.ThrowIfNull(text);

            var builder = new StringBuilder(text.Length);

            foreach (char character in text)
            {
                builder.Append(char.IsControl(character) || WindowsFileNames.ForbiddenCharacters.Contains(character) ? '_' : character);
            }

            return builder.ToString();
        }
    }
}
