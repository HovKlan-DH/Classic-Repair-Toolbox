using System;
using System.IO;
using System.Text;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // Whether a submitted file's BYTES are what its NAME says (security review, 2026-09-25).
    //
    // *** THE EXTENSION IS CHOSEN BY THE CONTRIBUTOR; THE BYTES ARE WHAT GETS OPENED. *** Every
    // published file is synced to every user's disk, and CRT hands documents to the operating
    // board to open. A ".png" that is really an executable, or a ".txt" that is really a
    // script, only needs a user to open it. So the first bytes are checked against the format the
    // name claims, and a mismatch refuses the submission.
    //
    // WHAT THIS IS NOT: a decoder. It checks the signature every format opens with - enough to
    // refuse a file of the wrong KIND - but a well-formed signature on a deliberately malformed
    // image still passes. Decoding every image on the server would need an imaging library there,
    // which is a dependency decision for the project owner rather than something to add in passing.
    //
    // Pure: bytes in, verdict out. The caller reads the first SampleBytes of the file.
    // ###########################################################################################
    public static class SubmissionContentRules
    {
        // How much of the file the caller should read. Enough for every signature below and for a
        // meaningful look inside a text file, small enough to read for 1,200 files without noticing.
        public const int SampleBytes = 64 * 1024;

        // A PDF's "%PDF-" header may be preceded by junk; readers accept it within the first 1 KB,
        // so this does too - refusing a PDF every viewer opens would reject real board documents.
        private const int PdfHeaderWindow = 1024;

        private static readonly byte[] PngSignature = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

        // ###########################################################################################
        // How many opening bytes Matches actually needs for this file's type - a signature for an
        // image, the header window for a PDF, the full sample for text (whose NUL test gets
        // stronger the more it sees). Lets a caller checking thousands of files read a few bytes
        // of each image rather than 64 KB of every one.
        // ###########################################################################################
        public static int BytesNeeded(string? path) =>
            Path.GetExtension(path ?? string.Empty).ToLowerInvariant() switch
            {
                ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".webp" => 32,
                ".pdf" => SubmissionContentRules.PdfHeaderWindow,
                OscilloscopeRecording.Extension => OscilloscopeRecording.BytesNeeded,
                _ => SubmissionContentRules.SampleBytes
            };

        // ###########################################################################################
        // Do these first bytes match the format the path's extension names?
        //
        // `head` is the first SampleBytes of the file (or all of it, when shorter). An extension
        // this class does not know is refused: SubmissionFileRules only admits extensions listed
        // here, so reaching the default arm means the two lists have drifted, which must fail
        // closed rather than wave the file through.
        // ###########################################################################################
        public static bool Matches(string? path, ReadOnlySpan<byte> head, out string reason)
        {
            reason = string.Empty;

            string extension = Path.GetExtension(path ?? string.Empty).ToLowerInvariant();

            // The board's deep capture screens (2026-12-08), the one .json taken - by its name. From its opening bytes only that it is
            // a JSON object of text; MatchesWholeFile reads the whole of it.
            if (RecordingScreen.IsScreensFile(path))
            {
                bool opens = SubmissionContentRules.LooksLikeText(head) && SubmissionContentRules.OpensWith(head, (byte)'{');
                reason = opens ? string.Empty : "Its contents are not the board's deep capture screens, although its name says they are.";
                return opens;
            }

            // ###########################################################################################
            // *** AN IMAGE NAME ACCEPTS ANY REAL IMAGE, not only the format the extension names. ***
            //
            // Three images every Commodore board cites are misnamed in the published tree - a PNG
            // saved as "VIC-20 memory map basic screen color.jpg", and JPEGs saved as
            // "7700_251641-02_PLA.png" and "74LS125.png" (found by SubmissionRulesShippedDataTests).
            // Every viewer, the app and the review screen decode them by their content, so they
            // work; refusing them would have made every Commodore board unsubmittable. What
            // matters is that an image NAME carries image BYTES - a program renamed ".png" is
            // still refused.
            // ###########################################################################################
            bool matches = extension switch
            {
                ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".webp" => SubmissionContentRules.IsImage(head),
                ".pdf" => head[..Math.Min(head.Length, SubmissionContentRules.PdfHeaderWindow)].IndexOf("%PDF-"u8) >= 0,
                ".txt" or ".html" or ".htm" => SubmissionContentRules.LooksLikeText(head),

                // Its whole head: what it says its points are must be what a recording's can be, as every CRT
                // that downloads it reads it.
                OscilloscopeRecording.Extension => OscilloscopeRecording.TryReadHeader(head, out _, out _),

                // A board's KiCad data (2026-09-26). The board and schematic files are s-expression
                // text ("(kicad_pcb ..."), the project file is JSON - so each must be text AND open
                // with its format's own first character, which refuses a renamed executable and a
                // file of the wrong KiCad kind alike.
                ".kicad_pcb" or ".kicad_sch" =>
                    SubmissionContentRules.LooksLikeText(head) && SubmissionContentRules.OpensWith(head, (byte)'('),
                ".kicad_pro" =>
                    SubmissionContentRules.LooksLikeText(head) && SubmissionContentRules.OpensWith(head, (byte)'{'),

                _ => false
            };

            if (!matches)
            {
                reason = extension switch
                {
                    ".kicad_pcb" or ".kicad_sch" or ".kicad_pro" =>
                        "It does not look like a KiCad file of that kind. KiCad saves these as plain " +
                        "text; export the project again from KiCad rather than renaming a file.",
                    ".txt" or ".html" or ".htm" =>
                        "It does not look like a text file. Text files must be saved as plain text " +
                        "(UTF-8), not as a document or program.",
                    "" => "It has no file type.",
                    OscilloscopeRecording.Extension => "Its contents are not an oscilloscope recording, although its name says it is one.",
                    ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".webp" =>
                        "Its contents are not an image, although its name says it is one.",
                    _ => $"Its contents are not a {extension.TrimStart('.').ToUpperInvariant()} file, " +
                         "although its name says it is."
                };
            }

            return matches;
        }

        // ###########################################################################################
        // The whole content check for one submitted file (code review, 2026-10-11): its opening
        // bytes (Matches) and - for a KiCad schematic - every sheet it names, anywhere in the file
        // (KiCadSheetReferences). Finalise and the publish to BETA both ask this one method, so the
        // two cannot drift apart.
        //
        // `open` opens the whole file's BYTES, and is called only when a rule reads past `head` - a KiCad file is read as text here
        // the way CRT reads one (UTF-8 unless a byte order mark says otherwise), the board's deep capture screens as the very bytes
        // every CRT reads (code review loop, 2026-12-09, Security: decoded first, a byte order mark was dropped and a byte no UTF-8
        // has replaced, so a file every CRT refuses passed). Null - the file has gone since its caller verified it - passes that
        // part: a publish verifies every file again before it writes anything.
        //
        // *** A KiCad STRAGGLER PASSES (code review, 2026-10-25). *** A name in "KiCad data" of a type
        // CRT does not read is admitted only as the bytes the published board already lists under it
        // (SubmissionKiCadFiles.IsStraggler) - there is nothing new to check, and the publish never
        // writes it (its bytes are unchanged). Matches alone still refuses the type, for any caller
        // judging a file that is not a submission's.
        //
        // *** A FILE OF NO BYTES IS REFUSED FIRST, WHATEVER ITS TYPE (owner decision, 2026-11-02: "Refuse
        // empty files"; SubmissionFileRules). *** Here, not in Matches: an empty text file is still
        // text, which is all a feedback attachment needs to be.
        // ###########################################################################################
        public static bool MatchesWholeFile(string? path, ReadOnlySpan<byte> head, Func<Stream?> open, out string reason)
        {
            ArgumentNullException.ThrowIfNull(open);

            reason = string.Empty;

            if (head.IsEmpty)
            {
                reason = "It is an empty file - it holds no bytes.";
                return false;
            }

            if (SubmissionKiCadFiles.IsStraggler(path))
                return true;

            if (!SubmissionContentRules.Matches(path, head, out reason))
                return false;

            // ###########################################################################################
            // *** THE BOARD'S DEEP CAPTURE SCREENS ARE READ WHOLE (2026-12-08; RecordingScreen) *** - every entry, its numbers and its
            // trace unpacked - and none larger than RecordingScreen.MaximumBytes is read past it. That each trace is a picture of the
            // recording its entry names is not asked: the server reads no recording.
            // ###########################################################################################
            if (RecordingScreen.IsScreensFile(path))
            {
                using Stream? screens = open();
                return screens is null || SubmissionContentRules.AreScreens(screens, out reason);
            }

            if (!KiCadSheetReferences.AppliesTo(path))
                return true;

            using Stream? bytes = open();

            if (bytes is null)
                return true;

            using var text = new StreamReader(bytes, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);

            return KiCadSheetReferences.Check(path!, text, out reason);
        }

        // Bytes read whole as the board's deep capture screens, as every CRT reads them (RecordingScreens.ReadFile) - never more of
        // them than any can be.
        private static bool AreScreens(Stream stream, out string reason)
        {
            // As large as the file says it is where it can - a screens file is some kilobytes a capture - never more than one past
            // the most any can be (code review loop, round 2: 4 MiB at every finalise and publish).
            int size = stream.CanSeek ? (int)Math.Min(stream.Length + 1, RecordingScreen.MaximumBytes + 1L) : RecordingScreen.MaximumBytes + 1;
            var buffer = new byte[size];
            int read = 0;

            while (read < buffer.Length && stream.Read(buffer, read, buffer.Length - read) is int got and > 0)
            {
                read += got;
            }

            if (read > RecordingScreen.MaximumBytes)
            {
                reason = "It is larger than any file of deep capture screens.";
                return false;
            }

            if (RecordingScreen.TryRead(buffer.AsSpan(0, read), out _, out reason))
                return true;

            reason = $"It is not the board's deep capture screens: {reason}";
            return false;
        }

        // The opening bytes of any of the five image formats board data carries.
        private static bool IsImage(ReadOnlySpan<byte> head) =>
            head.StartsWith(SubmissionContentRules.PngSignature) ||
            (head.Length >= 3 && head[0] == 0xFF && head[1] == 0xD8 && head[2] == 0xFF) ||
            head.StartsWith("GIF87a"u8) ||
            head.StartsWith("GIF89a"u8) ||
            (head.Length >= 26 && head.StartsWith("BM"u8)) ||
            (head.Length >= 12 && head.StartsWith("RIFF"u8) && head.Slice(8, 4).SequenceEqual("WEBP"u8));

        // ###########################################################################################
        // Does the text open with this character - after any whitespace and an optional UTF-8 BOM,
        // both of which a KiCad file saved through another editor can legitimately start with?
        // ###########################################################################################
        private static bool OpensWith(ReadOnlySpan<byte> head, byte opener)
        {
            ReadOnlySpan<byte> bom = [0xEF, 0xBB, 0xBF];

            if (head.StartsWith(bom))
                head = head[bom.Length..];

            foreach (byte value in head)
            {
                if (value is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')
                    continue;

                return value == opener;
            }

            return false;
        }

        // ###########################################################################################
        // Text is text: no NUL byte anywhere in the sample. Every executable, archive, image and
        // office document carries NUL bytes within its first few kilobytes, while no plain text
        // file does - so this one test refuses all of them without needing to know which is which.
        //
        // UTF-16 text also carries NULs and is refused too, deliberately: the rest of the tree is
        // UTF-8, and the message says how to save it.
        // ###########################################################################################
        private static bool LooksLikeText(ReadOnlySpan<byte> head) => head.IndexOf((byte)0) < 0;
    }
}
