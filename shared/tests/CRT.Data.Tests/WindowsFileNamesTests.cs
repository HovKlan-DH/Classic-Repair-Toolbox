using Handlers.DataHandling;
using Xunit;

namespace CRT.Data.Tests
{
    // What Windows will not take as a file or folder name - the one rule a submitted path
    // (SubmissionPathRules), a new board's names (NewBoardIdentity), a picked file's name
    // (ComponentPaneFileNames) and a feedback attachment's are all held to (code review loop, 2026-12-17).
    public sealed class WindowsFileNamesTests
    {
        // Every name Microsoft's "Naming Files, Paths, and Namespaces" lists, the superscript digits
        // included ("Windows recognizes the 8-bit ISO/IEC 8859-1 superscript digits ... as digits"),
        // and the console's CONIN$ and CONOUT$, which Python's ntpath.isreserved holds too.
        [Theory]
        [InlineData("CON")]
        [InlineData("PRN")]
        [InlineData("AUX")]
        [InlineData("NUL")]
        [InlineData("CONIN$")]
        [InlineData("CONOUT$")]
        [InlineData("COM1")]
        [InlineData("COM5")]
        [InlineData("COM9")]
        [InlineData("COM\u00B9")]
        [InlineData("COM\u00B2")]
        [InlineData("COM\u00B3")]
        [InlineData("LPT1")]
        [InlineData("LPT5")]
        [InlineData("LPT9")]
        [InlineData("LPT\u00B9")]
        [InlineData("LPT\u00B2")]
        [InlineData("LPT\u00B3")]
        public void Every_listed_device_name_is_a_device_whatever_follows_it(string name)
        {
            Assert.True(WindowsFileNames.IsDevice(name));
            Assert.True(WindowsFileNames.IsDevice(name.ToLowerInvariant()));
            Assert.True(WindowsFileNames.IsDevice(name + ".txt"));

            // "NUL.txt and NUL.tar.gz are both equivalent to NUL" - the FIRST dot decides, which
            // Path.GetFileNameWithoutExtension ("NUL.tar") did not.
            Assert.True(WindowsFileNames.IsDevice(name + ".tar.gz"));

            // Windows leaves the spaces before the dot out too.
            Assert.True(WindowsFileNames.IsDevice(name + " .png"));
            Assert.True(WindowsFileNames.IsDevice(name + "   "));
        }

        // The part that makes a name a device's is handed back as the name spells it, so a refusal can
        // say what is wrong with "AUX.old.kicad_sch" - the whole name is no device.
        [Theory]
        [InlineData("AUX.old.kicad_sch", "AUX")]
        [InlineData("con .png", "con")]
        [InlineData("Nul", "Nul")]
        public void The_device_a_name_is_is_handed_back_as_it_is_spelt(string name, string device)
        {
            Assert.True(WindowsFileNames.IsDevice(name, out string found));
            Assert.Equal(device, found);
        }

        // A device name inside a longer name, or after the first dot, is no device - real names hold
        // such words ("NUL-modem cable.pdf", a "my.con.png" a contributor's camera wrote). COM0 and LPT0
        // are neither Microsoft's list nor Python's.
        [Theory]
        [InlineData("CONSOLE")]
        [InlineData("CON1")]
        [InlineData("COM10")]
        [InlineData("COM0")]
        [InlineData("LPT0")]
        [InlineData("COM")]
        [InlineData("CONIN")]
        [InlineData("AUXILIARY.pdf")]
        [InlineData("NUL-modem cable.pdf")]
        [InlineData("my.CON.png")]
        [InlineData(".CON")]
        [InlineData(" CON.png")]
        [InlineData("")]
        [InlineData(null)]
        public void A_name_that_only_holds_a_device_name_is_no_device(string? name)
        {
            Assert.False(WindowsFileNames.IsDevice(name, out string device));
            Assert.Empty(device);
        }

        // Windows' own characters, and no other: a "#", a "&" or a space is a name's to have.
        [Fact]
        public void The_characters_Windows_forbids_are_found_and_no_others()
        {
            foreach (char forbidden in "\\/:*?\"<>|")
            {
                Assert.Equal(forbidden, WindowsFileNames.ForbiddenCharacterIn("power" + forbidden + "io.kicad_sch"));
            }

            Assert.Equal('|', WindowsFileNames.ForbiddenCharacterIn("a|b?c"));
            Assert.Null(WindowsFileNames.ForbiddenCharacterIn("C64 #2 & (rev B) - 50% [PAL].png"));
            Assert.Null(WindowsFileNames.ForbiddenCharacterIn(string.Empty));
            Assert.Null(WindowsFileNames.ForbiddenCharacterIn(null));
        }

        // A name made portable is one Windows takes: every forbidden sign and control character "_", a
        // device's name given a "_" before it - and a name that was fine the very same string.
        [Theory]
        [InlineData("What?.png", "What_.png")]
        [InlineData("a<b>\"c\"|d*e:f", "a_b__c__d_e_f")]
        [InlineData("tab\there", "tab_here")]
        [InlineData("CON.old.txt", "_CON.old.txt")]
        [InlineData("con .png", "_con .png")]
        [InlineData("COM\u00B9", "_COM\u00B9")]
        [InlineData("CON?.png", "CON_.png")]
        [InlineData("Service manual.pdf", "Service manual.pdf")]
        [InlineData("..", "..")]
        [InlineData(".", ".")]
        [InlineData("", "")]
        public void A_name_made_portable_is_one_windows_takes(string name, string portable)
        {
            Assert.Equal(portable, WindowsFileNames.Portable(name));

            if (portable.Length > 0 && portable != "." && portable != "..")
            {
                Assert.Null(WindowsFileNames.ForbiddenCharacterIn(portable));
                Assert.False(WindowsFileNames.IsDevice(portable));
            }
        }
    }
}
