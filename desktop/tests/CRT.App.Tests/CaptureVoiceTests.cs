using System.Buffers.Binary;
using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// What a round of "Capture from oscilloscope pin-by-pin" says out loud (CaptureVoice; owner requests, 2026-12-08: "use a speech engine to
// say the number I need to probe next", "simply state "Redo" or alike, if I need to do the pin again", "a good quality and clear voice"):
// the words, and the clips CRT carries for them - every pin of every case CRT knows, each a plain WAV that winmm plays as it is.
// ###########################################################################################
public sealed class CaptureVoiceTests
{
    // The next pin is said by its number, as a pin's text starts with it ("2 [64K]" is pin 2).
    [Fact]
    public void The_next_pin_is_said_by_its_number()
    {
        CaptureSaying fourteen = CaptureVoice.NextPin("14")!;

        Assert.Equal("Pin 14", fourteen.Words);
        Assert.Equal(["Pin 14.wav"], fourteen.Clips);
        Assert.Equal("Pin 2", CaptureVoice.NextPin("2 [64K]")!.Words);
        Assert.Equal("Pin 208", CaptureVoice.NextPin(" 208 ")!.Words);
    }

    // A pin named rather than numbered, past the last clip or no pin at all has no clip - the long beep stands for it.
    [Theory]
    [InlineData("A1")]
    [InlineData("12V")]
    [InlineData("209")]
    [InlineData("0")]
    [InlineData("")]
    [InlineData(null)]
    public void A_pin_with_no_clip_is_not_said(string? pin)
    {
        Assert.Null(CaptureVoice.NextPin(pin));
    }

    // The same pin again is "Redo" and the pin - "Redo" alone where the pin has no clip. The round's end is "Done".
    [Fact]
    public void The_same_pin_again_is_Redo_and_the_pin_and_the_end_is_Done()
    {
        CaptureSaying redo = CaptureVoice.Redo("14");

        Assert.Equal("Redo pin 14", redo.Words);
        Assert.Equal(["Redo.wav", "Pin 14.wav"], redo.Clips);

        CaptureSaying named = CaptureVoice.Redo("A1");

        Assert.Equal("Redo", named.Words);
        Assert.Equal(["Redo.wav"], named.Clips);

        Assert.Equal("Done", CaptureVoice.Done.Words);
        Assert.Equal(["Done.wav"], CaptureVoice.Done.Clips);
    }

    // Every case CRT names has every pin said: a QFP-208 is the largest - a larger case added would go past the clips.
    [Fact]
    public void Every_pin_of_every_case_CRT_names_has_a_clip()
    {
        int largest = ComponentVocabulary.Packages.Select(ComponentVocabulary.PinCountOf).Max() ?? 0;

        Assert.Equal(208, largest);
        Assert.True(CaptureVoice.HighestPin >= largest, $"A {largest}-pin case has pins past the last clip, pin {CaptureVoice.HighestPin}");
    }

    // The clips CRT carries are exactly those it says - the zip made again (make-capture-voice.py) must hold them all, and nothing more.
    [Fact]
    public void CRT_carries_every_clip_it_says_and_no_other()
    {
        Assert.Equal(CaptureVoice.AllClips().Order(StringComparer.Ordinal), CaptureVoice.ClipNames().Order(StringComparer.Ordinal));
        Assert.Null(CaptureVoice.ClipBytes("Pin 209.wav"));
    }

    // ###########################################################################################
    // Each clip a plain WAV of one form - 16-bit mono PCM at Kokoro's 24 kHz, as winmm's PlaySound plays it with no codec - holding a
    // word or a few: some sound, never minutes of it.
    // ###########################################################################################
    [Fact]
    public void Every_clip_is_a_short_16_bit_mono_PCM_WAV_at_24_kHz()
    {
        foreach (string name in CaptureVoice.AllClips())
        {
            byte[] wav = CaptureVoice.ClipBytes(name)!;
            Assert.NotNull(wav);

            (int format, int channels, int rate, int bits, int dataBytes) = CaptureVoiceTests.Read(wav);

            Assert.True((1, 1, 24_000, 16) == (format, channels, rate, bits), $"[{name}] is format {format}, {channels} channels, {rate} Hz, {bits} bits");

            double seconds = dataBytes / 2.0 / rate;
            Assert.True(seconds is > 0.2 and < 2.5, $"[{name}] lasts {seconds:0.00} s");
        }
    }

    // A WAV's form and how many bytes of sound it holds, read chunk by chunk.
    private static (int Format, int Channels, int Rate, int Bits, int DataBytes) Read(byte[] wav)
    {
        Assert.Equal("RIFF", Encoding.ASCII.GetString(wav, 0, 4));
        Assert.Equal("WAVE", Encoding.ASCII.GetString(wav, 8, 4));

        (int Format, int Channels, int Rate, int Bits)? form = null;
        int? data = null;

        for (int at = 12; at + 8 <= wav.Length;)
        {
            string id = Encoding.ASCII.GetString(wav, at, 4);
            int size = BinaryPrimitives.ReadInt32LittleEndian(wav.AsSpan(at + 4));
            ReadOnlySpan<byte> body = wav.AsSpan(at + 8, size);

            if (id == "fmt ")
            {
                form = (BinaryPrimitives.ReadInt16LittleEndian(body), BinaryPrimitives.ReadInt16LittleEndian(body[2..]),
                        BinaryPrimitives.ReadInt32LittleEndian(body[4..]), BinaryPrimitives.ReadInt16LittleEndian(body[14..]));
            }
            else if (id == "data")
            {
                data = size;
            }

            at += 8 + size + (size % 2);
        }

        Assert.NotNull(form);
        Assert.NotNull(data);
        return (form.Value.Format, form.Value.Channels, form.Value.Rate, form.Value.Bits, data.Value);
    }
}
