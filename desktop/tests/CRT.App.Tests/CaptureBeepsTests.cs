using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The sounds of capturing with the eyes on the board (CaptureBeeps): told apart by how many beeps, how long and which way they go (owner
// requests, 2026-12-02: "one short been ... when it recognizes the trigger ... two higher-pitched beeps when I can lift my probe, and then a
// longer beep ... That's it", and 2026-12-08: "another distinct sound for that, so I know I need to repeat the same pin"). Their pitches and
// lengths are the owner's to tweak, so no test holds them - only that the higher are higher, the longer is longer and the falling fall.
public sealed class CaptureBeepsTests
{
    private static List<(int Frequency, int Milliseconds)> Tones(CaptureBeep beep) => [.. CaptureBeeps.TonesOf(beep).Where(tone => tone.Frequency > 0)];

    [Fact]
    public void There_are_four_sounds_one_short_two_higher_one_long_and_three_falling()
    {
        Assert.Equal([CaptureBeep.Felt, CaptureBeep.Lift, CaptureBeep.Ready, CaptureBeep.Again], Enum.GetValues<CaptureBeep>());

        (int Frequency, int Milliseconds) felt = Assert.Single(Tones(CaptureBeep.Felt));
        List<(int Frequency, int Milliseconds)> lift = Tones(CaptureBeep.Lift);

        Assert.Equal(2, lift.Count);
        Assert.All(lift, tone => Assert.True(tone.Frequency > felt.Frequency));
        Assert.True(Assert.Single(Tones(CaptureBeep.Ready)).Milliseconds > felt.Milliseconds);

        // The same pin again: three, each lower than the one before - no other sound has three, nor goes down.
        List<(int Frequency, int Milliseconds)> again = Tones(CaptureBeep.Again);

        Assert.Equal(3, again.Count);
        Assert.True(again[0].Frequency > again[1].Frequency && again[1].Frequency > again[2].Frequency);
    }

    // A deep capture's trigger is heard once, and its memory full - or a steady pin's screen kept - is the probe's to lift.
    [Fact]
    public void A_deep_capture_s_steps_sound_as_it_triggers_and_as_the_probe_may_be_lifted()
    {
        Assert.Null(CaptureBeeps.Of(DeepCaptureStage.Waiting, triggerHeard: false));
        Assert.Equal(CaptureBeep.Felt, CaptureBeeps.Of(DeepCaptureStage.Triggered, triggerHeard: false));
        Assert.Null(CaptureBeeps.Of(DeepCaptureStage.Triggered, triggerHeard: true));
        Assert.Equal(CaptureBeep.Lift, CaptureBeeps.Of(DeepCaptureStage.Full, triggerHeard: true));
        Assert.Equal(CaptureBeep.Lift, CaptureBeeps.Of(DeepCaptureStage.Steady, triggerHeard: false));
        Assert.Null(CaptureBeeps.Of(DeepCaptureStage.Reading, triggerHeard: true));
    }

    // With "ENTER to start capture" the long beep follows a capture alone (owner request, 2026-12-04) - else it is heard whenever the probe
    // is seen in the air.
    [Theory]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, true, true)]
    public void With_ENTER_to_start_capture_the_long_beep_follows_a_capture(bool enterToCapture, bool afterCapture, bool heard)
    {
        Assert.Equal(heard, CaptureBeeps.IsReadyHeard(enterToCapture, afterCapture));
    }

    // In the range Windows' beep can make, whatever they are tweaked to.
    [Fact]
    public void Every_tone_is_one_Windows_can_make() =>
        Assert.All(Enum.GetValues<CaptureBeep>().SelectMany(Tones), tone => Assert.InRange(tone.Frequency, 37, 32767));
}
