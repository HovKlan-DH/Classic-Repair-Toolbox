using System;
using System.IO;
using System.Linq;
using System.Text;
using Handlers.DataHandling;
using Xunit;

namespace CRT.Data.Tests
{
    // ###########################################################################################
    // Covers SubmissionContentRules - whether a submitted file's opening bytes are what its name
    // claims (security review, 2026-09-25).
    //
    // The name is chosen by the contributor; the bytes are what a user's machine opens. Each test
    // below is one way those two could disagree and have to be refused, or one legitimate shape a
    // real board file takes that must not be.
    // ###########################################################################################
    public sealed class SubmissionContentRulesTests
    {
        private static readonly byte[] Png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13];

        private static readonly byte[] Jpeg = [0xFF, 0xD8, 0xFF, 0xE0, 0, 16];

        private static readonly byte[] WindowsExecutable = [(byte)'M', (byte)'Z', 0x90, 0, 3, 0, 0, 0];

        private static bool Matches(string path, byte[] head) =>
            SubmissionContentRules.Matches(path, head, out _);

        [Fact]
        public void Each_allowed_type_passes_with_its_real_signature()
        {
            Assert.True(SubmissionContentRulesTests.Matches("a.png", SubmissionContentRulesTests.Png));
            Assert.True(SubmissionContentRulesTests.Matches("a.jpg", SubmissionContentRulesTests.Jpeg));
            Assert.True(SubmissionContentRulesTests.Matches("a.jpeg", SubmissionContentRulesTests.Jpeg));
            Assert.True(SubmissionContentRulesTests.Matches("a.gif", Encoding.ASCII.GetBytes("GIF89a....")));
            Assert.True(SubmissionContentRulesTests.Matches("a.gif", Encoding.ASCII.GetBytes("GIF87a....")));
            Assert.True(SubmissionContentRulesTests.Matches("a.bmp", Encoding.ASCII.GetBytes("BM" + new string('x', 30))));
            Assert.True(SubmissionContentRulesTests.Matches("a.webp", Encoding.ASCII.GetBytes("RIFF\u0001\u0002\u0003\u0004WEBPVP8 ")));
            Assert.True(SubmissionContentRulesTests.Matches("a.pdf", Encoding.ASCII.GetBytes("%PDF-1.7\n")));
            Assert.True(SubmissionContentRulesTests.Matches("a.txt", Encoding.UTF8.GetBytes("Pin 3 reads 5.0V (\u00b1 5%)")));
            Assert.True(SubmissionContentRulesTests.Matches("a.html", Encoding.UTF8.GetBytes("<!DOCTYPE html><html></html>")));
        }

        // The extension is read case-insensitively, as everywhere else it decides a file TYPE -
        // the shipped tree carries .PDF and .JPG alongside .pdf and .jpg.
        [Fact]
        public void An_upper_case_extension_is_the_same_type()
        {
            Assert.True(SubmissionContentRulesTests.Matches("SCAN.JPG", SubmissionContentRulesTests.Jpeg));
            Assert.True(SubmissionContentRulesTests.Matches("Manual.PDF", Encoding.ASCII.GetBytes("%PDF-1.4")));
        }

        // THE attack this class exists for: a program renamed to something a user would open.
        [Theory]
        [InlineData("board.png")]
        [InlineData("board.jpg")]
        [InlineData("manual.pdf")]
        [InlineData("notes.txt")]
        [InlineData("page.html")]
        public void An_executable_wearing_a_document_name_is_refused(string path)
        {
            Assert.False(SubmissionContentRulesTests.Matches(path, SubmissionContentRulesTests.WindowsExecutable));
        }

        // ###########################################################################################
        // *** AN IMAGE NAMED AS ANOTHER IMAGE FORMAT IS ACCEPTED, and that was learned from data. ***
        //
        // The first version refused it, and SubmissionRulesShippedDataTests failed on three images
        // every Commodore board cites: a PNG saved as ".jpg" and two JPEGs saved as ".png". They
        // decode fine everywhere, by content. Refusing them made every Commodore board
        // unsubmittable - the third time this pipeline would have rejected published data.
        // ###########################################################################################
        [Fact]
        public void An_image_of_one_format_named_as_another_is_accepted()
        {
            Assert.True(SubmissionContentRulesTests.Matches("photo.jpg", SubmissionContentRulesTests.Png));
            Assert.True(SubmissionContentRulesTests.Matches("photo.png", SubmissionContentRulesTests.Jpeg));
        }

        // ...but an image NAME must still carry image BYTES. A PDF or text named ".png" is refused.
        [Fact]
        public void A_non_image_named_as_an_image_is_refused()
        {
            Assert.False(SubmissionContentRulesTests.Matches("photo.png", Encoding.ASCII.GetBytes("%PDF-1.7")));
            Assert.False(SubmissionContentRulesTests.Matches("photo.jpg", Encoding.ASCII.GetBytes("<html>")));
        }

        // Readers accept a PDF whose header follows some leading junk, within the first kilobyte -
        // and real scanned manuals do this. Refusing them would reject real board documents.
        [Fact]
        public void A_pdf_header_after_leading_bytes_is_accepted_within_the_first_kilobyte()
        {
            byte[] late = Enumerable.Repeat((byte)' ', 500).Concat(Encoding.ASCII.GetBytes("%PDF-1.3")).ToArray();
            byte[] tooLate = Enumerable.Repeat((byte)' ', 2000).Concat(Encoding.ASCII.GetBytes("%PDF-1.3")).ToArray();

            Assert.True(SubmissionContentRulesTests.Matches("a.pdf", late));
            Assert.False(SubmissionContentRulesTests.Matches("a.pdf", tooLate));
        }

        // Text is text: any NUL refuses it. That one test covers executables, archives, images and
        // UTF-16 alike - and the message says how to save it instead.
        [Fact]
        public void A_text_file_carrying_a_NUL_byte_is_refused_with_advice()
        {
            byte[] utf16 = Encoding.Unicode.GetBytes("hello");

            Assert.False(SubmissionContentRules.Matches("notes.txt", utf16, out string reason));
            Assert.Contains("UTF-8", reason, StringComparison.Ordinal);
        }

        // An empty text file is still text; an empty image is not an image.
        [Fact]
        public void An_empty_file_is_text_but_never_an_image()
        {
            Assert.True(SubmissionContentRulesTests.Matches("empty.txt", []));
            Assert.False(SubmissionContentRulesTests.Matches("empty.png", []));
            Assert.False(SubmissionContentRulesTests.Matches("empty.pdf", []));
        }

        // An extension this class does not know fails CLOSED - SubmissionFileRules should never let
        // one through, and if the two lists drift, a file of unknown type must not pass on that.
        [Theory]
        [InlineData("a.svg")]
        [InlineData("a.exe")]
        [InlineData("a.json")]
        [InlineData("a")]
        public void An_unknown_type_never_matches(string path)
        {
            Assert.False(SubmissionContentRulesTests.Matches(path, Encoding.ASCII.GetBytes("<svg></svg>")));
        }

        // The allowlist and this class must know the same types - a type added to one only would
        // either refuse everything of that type (here) or let it through unchecked.
        [Fact]
        public void Every_allowed_extension_has_a_content_rule()
        {
            foreach (string extension in SubmissionFileRules.AllowedExtensions)
            {
                string path = "file" + extension;
                byte[] sample = extension switch
                {
                    ".png" => SubmissionContentRulesTests.Png,
                    ".jpg" or ".jpeg" => SubmissionContentRulesTests.Jpeg,
                    ".gif" => Encoding.ASCII.GetBytes("GIF89a"),
                    ".bmp" => Encoding.ASCII.GetBytes("BM" + new string('x', 30)),
                    ".webp" => Encoding.ASCII.GetBytes("RIFF1234WEBP"),
                    ".pdf" => Encoding.ASCII.GetBytes("%PDF-1.7"),
                    OscilloscopeRecording.Extension => SubmissionContentRulesTests.Recording(),
                    _ => Encoding.ASCII.GetBytes("plain text")
                };

                Assert.True(
                    SubmissionContentRulesTests.Matches(path, sample),
                    $"{extension} is allowed but has no content rule that accepts a real file of it.");
            }
        }

        private static byte[] Recording(int points = 2_000) => OscilloscopeRecording.Write(
            new OscilloscopeRecordingHeader
            {
                Points = points, MemoryPoints = points, SecondsPerPoint = 5e-10, VoltsPerCode = 0.04, ZeroCode = 51,
                SecondsPerDivision = 5e-5, VoltsPerDivision = 1, ScreenDivisions = 14, Coupling = "DC", TriggerSlope = "POS",
            },
            new byte[points]);

        private static byte[] Screens(int columns = 400)
        {
            var least = new byte[columns];
            var most = new byte[columns];

            for (int i = 0; i < columns; i++)
            {
                least[i] = (byte)(i % 200);
                most[i] = (byte)((i % 200) + 20);
            }

            var header = new RecordingScreenHeader
            {
                Columns = columns, ScreenDivisions = 14, SecondsPerDivision = 5e-5, VoltsPerDivision = 1, VoltsPerCode = 0.04, ZeroCode = 51,
                TriggerSlope = "POS", TriggerLevel = 1.5, Measured = true, Maximum = 5, Minimum = 0, Average = 2.5, Top = 5, Base = 0, Frequency = 1e6,
                Duty = 50,
            };

            return RecordingScreen.Write([RecordingScreen.Entry("Scope baseline/U8_12.crtrec", string.Empty, header, least, most)]);
        }

        private static bool WholeFileMatches(string path, byte[] file, out string reason) =>
            SubmissionContentRules.MatchesWholeFile(
                path, file.AsSpan(0, Math.Min(file.Length, SubmissionContentRules.SampleBytes)), () => new MemoryStream(file), out reason);

        private static string TraceOf(byte[] screens)
        {
            string text = Encoding.UTF8.GetString(screens);
            int from = text.IndexOf("\"trace\":\"", StringComparison.Ordinal) + "\"trace\":\"".Length;
            return text[from..text.IndexOf('"', from)];
        }

        // ###########################################################################################
        // THE BOARD'S DEEP CAPTURE SCREENS (2026-12-08) - the one .json a submission may carry, by its name - are checked WHOLE: their head
        // says only that they are text opening a JSON object; every screen is then read, its trace unpacked, so a trace not as long as its
        // screen says, a file cut short or one that is no screens is refused. Any other .json is no type a submission carries.
        // ###########################################################################################
        [Fact]
        public void The_boards_deep_capture_screens_are_checked_to_their_last_byte()
        {
            byte[] screens = SubmissionContentRulesTests.Screens();

            Assert.True(SubmissionContentRulesTests.Matches(RecordingScreen.FileName, screens));
            Assert.True(SubmissionContentRulesTests.WholeFileMatches(RecordingScreen.FileName, screens, out string reason), reason);

            // A screen of 400 columns holding a trace of 200: its head as good as any, the whole file not.
            byte[] changed = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(screens).Replace(
                SubmissionContentRulesTests.TraceOf(screens), SubmissionContentRulesTests.TraceOf(SubmissionContentRulesTests.Screens(200)), StringComparison.Ordinal));

            Assert.True(SubmissionContentRulesTests.Matches(RecordingScreen.FileName, changed));
            Assert.False(SubmissionContentRulesTests.WholeFileMatches(RecordingScreen.FileName, changed, out _));
            Assert.False(SubmissionContentRulesTests.WholeFileMatches(RecordingScreen.FileName, screens[..^10], out _));
            Assert.False(SubmissionContentRulesTests.WholeFileMatches(RecordingScreen.FileName, Encoding.UTF8.GetBytes("{\"something\":\"else\"}"), out _));
            Assert.False(SubmissionContentRulesTests.Matches(RecordingScreen.FileName, SubmissionContentRulesTests.Png));
            Assert.False(SubmissionContentRulesTests.Matches(RecordingScreen.FileName, SubmissionContentRulesTests.Recording()));

            // A file of no bytes, before anything is read.
            Assert.False(SubmissionContentRules.MatchesWholeFile(RecordingScreen.FileName, [], () => null, out _));

            // Another JSON file is no type a submission may carry, whatever it holds.
            Assert.False(SubmissionContentRulesTests.Matches("Scope baseline/other.json", screens));
            Assert.False(SubmissionFileRules.TryCheckName("Scope baseline/other.json", out _, out _));
            Assert.True(SubmissionFileRules.TryCheckName(RecordingScreen.FileName, out _, out _));
        }

        // ###########################################################################################
        // *** THE SCREENS ARE JUDGED BY THE VERY BYTES EVERY CRT READS (code review loop, 2026-12-09, Security). *** Read as text first, a
        // byte order mark was dropped and a byte no UTF-8 has was replaced, so a file every CRT refuses passed and was published - and
        // every deep capture of the board was then shown with no screen. The server now takes what CRT's own reader takes, no more.
        // ###########################################################################################
        [Fact]
        public void The_screens_are_judged_by_the_bytes_every_CRT_reads()
        {
            byte[] screens = SubmissionContentRulesTests.Screens();
            byte[] withBom = [0xEF, 0xBB, 0xBF, .. screens];
            byte[] notUtf8 = (byte[])screens.Clone();
            notUtf8[Encoding.UTF8.GetString(screens).IndexOf("U8_12", StringComparison.Ordinal)] = 0xFF;

            Assert.False(RecordingScreen.TryRead(notUtf8, out _, out _));

            foreach (byte[] file in new[] { screens, withBom, notUtf8 })
            {
                Assert.Equal(RecordingScreen.TryRead(file, out _, out _), SubmissionContentRulesTests.WholeFileMatches(RecordingScreen.FileName, file, out _));
            }
        }

        // A recording is told by its own head, from the bytes asked for - never a program or a picture by its name (2026-12-02).
        [Fact]
        public void A_recording_is_one_by_its_contents()
        {
            byte[] recording = SubmissionContentRulesTests.Recording(200_000);
            byte[] head = recording[..Math.Min(recording.Length, SubmissionContentRules.BytesNeeded("a.crtrec"))];

            Assert.True(SubmissionContentRulesTests.Matches("a.crtrec", head));
            Assert.False(SubmissionContentRulesTests.Matches("a.crtrec", SubmissionContentRulesTests.Png));
            Assert.False(SubmissionContentRulesTests.Matches("a.crtrec", Encoding.ASCII.GetBytes("MZ a program")));
            Assert.False(SubmissionContentRulesTests.Matches("a.png", head));
        }

        // ---------------------------------------------------------------------- KiCad data (2026-09-26)

        // ###########################################################################################
        // A KiCad file is plain text opening with its format's own first character - "(kicad_pcb"
        // for the s-expression board and schematic, "{" for the JSON project file. A BOM or leading
        // whitespace from another editor is fine; a renamed program, an image, or the wrong KiCad
        // kind is not.
        // ###########################################################################################
        [Theory]
        [InlineData("board.kicad_pcb", "(kicad_pcb (version 20240108))", true)]
        [InlineData("board.kicad_sch", "(kicad_sch (version 20240108))", true)]
        [InlineData("board.kicad_pro", "{ \"board\": {} }", true)]
        [InlineData("board.kicad_pcb", "{ \"board\": {} }", false)]
        [InlineData("board.kicad_pro", "(kicad_pcb)", false)]
        [InlineData("board.kicad_sch", "just some text", false)]
        public void A_KiCad_file_opens_with_its_formats_own_character(string path, string content, bool accepted)
        {
            Assert.Equal(accepted, SubmissionContentRulesTests.Matches(path, Encoding.UTF8.GetBytes(content)));
        }

        [Fact]
        public void A_KiCad_file_may_open_with_a_BOM_and_whitespace_but_never_carry_a_NUL()
        {
            byte[] withBom = [0xEF, 0xBB, 0xBF, (byte)' ', (byte)'\r', (byte)'\n', .. Encoding.UTF8.GetBytes("(kicad_sch)")];
            Assert.True(SubmissionContentRulesTests.Matches("a.kicad_sch", withBom));

            byte[] binary = [.. Encoding.UTF8.GetBytes("(kicad_pcb"), 0, 0x4D, 0x5A];
            Assert.False(SubmissionContentRulesTests.Matches("a.kicad_pcb", binary));
        }

        // ###########################################################################################
        // *** ONE CONTENT CHECK FOR FINALISE AND THE PUBLISH (code review, 2026-10-11). *** The
        // opening bytes, then - for a KiCad schematic only - every sheet the whole file names. The
        // whole file is opened only when that second part applies, and only once the bytes passed.
        // ###########################################################################################
        [Fact]
        public void The_whole_file_check_reads_a_schematics_sheets_after_its_opening_bytes()
        {
            const string Schematic = "Commodore/C64/250407/KiCad data/root.kicad_sch";
            string naming = "(kicad_sch (sheet (property \"Sheetfile\" \"//attacker.example/share/x.kicad_sch\")))";

            byte[] head = Encoding.UTF8.GetBytes(naming);
            int opened = 0;

            Assert.False(SubmissionContentRules.MatchesWholeFile(
                Schematic, head, () => { opened++; return new MemoryStream(Encoding.UTF8.GetBytes(naming)); }, out string reason));

            Assert.Equal(1, opened);
            Assert.Contains("//attacker.example/share/x.kicad_sch", reason, StringComparison.Ordinal);

            Assert.True(SubmissionContentRules.MatchesWholeFile(
                Schematic, head, () => new MemoryStream(Encoding.UTF8.GetBytes("(kicad_sch (sheet (property \"Sheetfile\" \"Pages/cpu.kicad_sch\")))")), out reason));
            Assert.Empty(reason);
        }

        // ###########################################################################################
        // *** A SUBMITTED FILE OF NO BYTES IS REFUSED WHATEVER ITS TYPE (owner decision, 2026-11-02:
        // "Refuse empty files"). *** What finalise and the publish ask, on the bytes themselves - so a
        // text type, which Matches passes (An_empty_file_is_text_but_never_an_image: a feedback
        // attachment), and a KiCad straggler, which skips the type check, are refused too.
        // ###########################################################################################
        [Theory]
        [InlineData("empty.txt")]
        [InlineData("empty.html")]
        [InlineData("empty.png")]
        [InlineData("empty.pdf")]
        [InlineData("Commodore/C64/250407/KiCad data/root.kicad_sch")]
        [InlineData("KiCad data/KiCad-traces.json")]
        public void A_submitted_file_of_no_bytes_is_refused_whatever_its_type(string path)
        {
            int opened = 0;

            Assert.False(SubmissionContentRules.MatchesWholeFile(path, [], () => { opened++; return null; }, out string reason));

            Assert.Contains("empty", reason, StringComparison.Ordinal);
            Assert.Equal(0, opened);
        }

        [Fact]
        public void The_whole_file_check_opens_nothing_when_the_bytes_fail_or_no_rule_reads_further()
        {
            int opened = 0;
            Func<Stream?> open = () => { opened++; return new MemoryStream(); };

            Assert.False(SubmissionContentRules.MatchesWholeFile(
                "Commodore/C64/250407/KiCad data/root.kicad_sch", SubmissionContentRulesTests.WindowsExecutable, open, out string reason));
            Assert.Contains("KiCad", reason, StringComparison.Ordinal);

            Assert.True(SubmissionContentRules.MatchesWholeFile(
                "Commodore/C64/250407/KiCad data/board.kicad_pcb", Encoding.UTF8.GetBytes("(kicad_pcb)"), open, out _));
            Assert.True(SubmissionContentRules.MatchesWholeFile("a.png", SubmissionContentRulesTests.Png, open, out _));

            Assert.Equal(0, opened);
        }

        // A blob gone since its caller verified it has no text to read: the sheet part passes - the
        // publish verifies every blob again before it writes anything.
        [Fact]
        public void The_whole_file_check_passes_the_sheet_part_of_a_file_that_has_gone()
        {
            Assert.True(SubmissionContentRules.MatchesWholeFile(
                "Commodore/C64/250407/KiCad data/root.kicad_sch", Encoding.UTF8.GetBytes("(kicad_sch)"), () => null, out _));
        }

        // Images need only their signature; text needs the whole sample. Reading 64 KB of every one
        // of a board's thousand images would be waste, reading 32 bytes of a text file a blind spot.
        [Fact]
        public void The_bytes_needed_fit_the_type()
        {
            Assert.True(SubmissionContentRules.BytesNeeded("a.png") < 64);
            Assert.Equal(1024, SubmissionContentRules.BytesNeeded("a.pdf"));
            Assert.Equal(SubmissionContentRules.SampleBytes, SubmissionContentRules.BytesNeeded("a.txt"));
            Assert.Equal(SubmissionContentRules.SampleBytes, SubmissionContentRules.BytesNeeded("a.unknown"));
        }

        // ###########################################################################################
        // The tests below were written from a Stryker mutation run of CRT.Data (2026-12-16/17): each
        // pins down something the rules do that no test held, so a change to it went unnoticed.
        // ###########################################################################################

        // Every image type needs only its signature, as a PNG does.
        [Theory]
        [InlineData("a.jpg")]
        [InlineData("a.jpeg")]
        [InlineData("a.gif")]
        [InlineData("a.bmp")]
        [InlineData("a.webp")]
        public void Every_image_type_needs_as_few_bytes_as_a_png(string path)
        {
            Assert.Equal(SubmissionContentRules.BytesNeeded("a.png"), SubmissionContentRules.BytesNeeded(path));
        }

        // A file that matches carries no reason, so nothing reads it as a refusal.
        [Fact]
        public void A_match_says_no_reason()
        {
            Assert.True(SubmissionContentRules.Matches("a.png", SubmissionContentRulesTests.Png, out string reason));
            Assert.Empty(reason);

            Assert.True(SubmissionContentRules.Matches(RecordingScreen.FileName, SubmissionContentRulesTests.Screens(), out reason));
            Assert.Empty(reason);
        }

        // The screens' head must be text AND open a JSON object - text alone, or a "{" with a NUL
        // after it, is not the board's screens.
        [Fact]
        public void The_screens_head_must_be_text_opening_a_JSON_object()
        {
            Assert.False(SubmissionContentRules.Matches(RecordingScreen.FileName, Encoding.UTF8.GetBytes("[1, 2, 3]"), out string reason));
            Assert.Contains("deep capture screens", reason, StringComparison.Ordinal);

            Assert.False(SubmissionContentRules.Matches(RecordingScreen.FileName, [(byte)'{', 0, (byte)'}'], out reason));
            Assert.Contains("deep capture screens", reason, StringComparison.Ordinal);
        }

        // Each refusal says what the file's name promised and its bytes are not - the contributor has
        // to know whether to export it again, save it as text or rename it.
        [Theory]
        [InlineData("board.kicad_pcb", "KiCad file of that kind")]
        [InlineData("board.kicad_sch", "KiCad file of that kind")]
        [InlineData("board.kicad_pro", "KiCad file of that kind")]
        [InlineData("notes.txt", "not look like a text file")]
        [InlineData("page.html", "not look like a text file")]
        [InlineData("page.htm", "not look like a text file")]
        [InlineData("no-type", "no file type")]
        [InlineData("a.crtrec", "not an oscilloscope recording")]
        [InlineData("a.png", "not an image")]
        [InlineData("a.jpg", "not an image")]
        [InlineData("a.jpeg", "not an image")]
        [InlineData("a.gif", "not an image")]
        [InlineData("a.bmp", "not an image")]
        [InlineData("a.webp", "not an image")]
        [InlineData("a.pdf", "not a PDF file, although its name says it is.")]
        public void Each_refusal_says_what_the_name_promised(string path, string phrase)
        {
            Assert.False(SubmissionContentRules.Matches(path, SubmissionContentRulesTests.WindowsExecutable, out string reason));

            Assert.Contains(phrase, reason, StringComparison.Ordinal);
        }

        [Fact]
        public void The_whole_file_check_must_be_given_a_way_to_open_the_file()
        {
            Assert.Throws<ArgumentNullException>(() =>
                SubmissionContentRules.MatchesWholeFile("a.png", SubmissionContentRulesTests.Png, null!, out _));
        }

        // A KiCad straggler passes untouched (its bytes are the published file's) - with no reason,
        // and nothing opened.
        [Fact]
        public void A_KiCad_straggler_passes_with_no_reason_and_nothing_opened()
        {
            int opened = 0;

            Assert.True(SubmissionContentRules.MatchesWholeFile(
                "KiCad data/KiCad-traces.json", SubmissionContentRulesTests.WindowsExecutable, () => { opened++; return null; }, out string reason));

            Assert.Empty(reason);
            Assert.Equal(0, opened);
        }

        // The screens are read whole, but never more of them than any can be: one byte past the most
        // is refused as too large - from a stream that knows its length and from one that does not.
        [Fact]
        public void Screens_larger_than_any_can_be_are_refused_unread_past_the_limit()
        {
            byte[] tooLarge = new byte[RecordingScreen.MaximumBytes + 1];
            Array.Fill(tooLarge, (byte)' ');
            tooLarge[0] = (byte)'{';

            Assert.False(SubmissionContentRules.MatchesWholeFile(
                RecordingScreen.FileName, tooLarge.AsSpan(0, 16), () => new MemoryStream(tooLarge), out string reason));
            Assert.Contains("larger than any file of deep capture screens", reason, StringComparison.Ordinal);

            Assert.False(SubmissionContentRules.MatchesWholeFile(
                RecordingScreen.FileName, tooLarge.AsSpan(0, 16), () => new OneWayStream(tooLarge), out reason));
            Assert.Contains("larger than any file of deep capture screens", reason, StringComparison.Ordinal);

            // Within the limit, a stream that does not know its length is read whole as well.
            byte[] screens = SubmissionContentRulesTests.Screens();
            Assert.True(SubmissionContentRules.MatchesWholeFile(
                RecordingScreen.FileName, screens, () => new OneWayStream(screens), out reason), reason);
        }

        // A file that is no screens says it is not the board's screens, and why.
        [Fact]
        public void Screens_that_cannot_be_read_say_they_are_not_the_boards_screens()
        {
            Assert.False(SubmissionContentRulesTests.WholeFileMatches(
                RecordingScreen.FileName, Encoding.UTF8.GetBytes("{\"something\":\"else\"}"), out string reason));

            Assert.StartsWith("It is not the board's deep capture screens: ", reason, StringComparison.Ordinal);
            Assert.True(reason.Length > "It is not the board's deep capture screens: ".Length);
        }

        // Every image format at the fewest bytes its signature needs, and a WEBP marker with no RIFF
        // before it is no image.
        [Fact]
        public void Each_image_signature_is_enough_at_its_shortest_and_only_whole()
        {
            Assert.True(SubmissionContentRulesTests.Matches("a.jpg", [0xFF, 0xD8, 0xFF]));
            Assert.False(SubmissionContentRulesTests.Matches("a.jpg", [0xFF, 0xD8]));

            Assert.True(SubmissionContentRulesTests.Matches("a.bmp", Encoding.ASCII.GetBytes("BM" + new string('x', 24))));
            Assert.False(SubmissionContentRulesTests.Matches("a.bmp", Encoding.ASCII.GetBytes("BM" + new string('x', 23))));

            Assert.True(SubmissionContentRulesTests.Matches("a.webp", Encoding.ASCII.GetBytes("RIFF1234WEBP")));
            Assert.False(SubmissionContentRulesTests.Matches("a.webp", Encoding.ASCII.GetBytes("XXXX1234WEBP")));
        }

        // A KiCad file of nothing but whitespace opens with nothing at all.
        [Fact]
        public void A_KiCad_file_of_only_whitespace_is_refused()
        {
            Assert.False(SubmissionContentRulesTests.Matches("a.kicad_sch", Encoding.UTF8.GetBytes("  \r\n\t ")));
            Assert.False(SubmissionContentRulesTests.Matches("a.kicad_pro", [0xEF, 0xBB, 0xBF]));
        }

        // A NUL is a NUL wherever it is - as the very first byte too.
        [Fact]
        public void A_text_file_opening_with_a_NUL_byte_is_refused()
        {
            Assert.False(SubmissionContentRulesTests.Matches("notes.txt", [0, (byte)'a', (byte)'b']));
            Assert.False(SubmissionContentRulesTests.Matches("a.kicad_sch", [0, (byte)'(']));
        }

        // A stream that can only be read forward and does not know its length, as a network stream.
        private sealed class OneWayStream(byte[] bytes) : Stream
        {
            private readonly MemoryStream inner = new(bytes);

            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override int Read(byte[] buffer, int offset, int count) => this.inner.Read(buffer, offset, count);
            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                    this.inner.Dispose();

                base.Dispose(disposing);
            }
        }
    }
}
