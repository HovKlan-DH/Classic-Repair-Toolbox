using Android.Content;
using Android.Media;
using Android.OS;
using Android.Runtime;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Android;

// ###########################################################################################
// A TAP'S CLICK AND VIBRATION (TapFeedback.ByHand), as Settings in the app has them.
//
// *** BOTH WERE ASKED FOR, AND THE OWNER'S GALAXY A17 GAVE NEITHER (2026-12-31). ***
// - The click is Android's own, asked for with a volume: that is the one for an app with a switch of
//   its own, and it is heard with the phone's touch sounds off, as they are on a new Samsung. A volume
//   below 0 is the phone's usual one for it. On silent the phone still gives none.
// - The vibration is Android's "click", a short sharp one as the iPhone's, on a phone whose motor makes
//   it. The A17's does not: what was asked for before (PerformHapticFeedback, ContextClick) it turned
//   down as "ignored_unsupported". Such a phone gets a plain one of 70 ms: its motor takes that long to
//   come up to speed, measured with the phone's own motion sensor. At 20 ms, what Android puts in the
//   click's place, the phone lay as still as before; at 45, what the phone gives its own buttons at the
//   strength it comes with, it moved a little; and the owner felt neither, though Android's log called
//   both "finished". 70 is that phone's own at its strongest. Given as a touch: none with those turned
//   off in the phone's settings, as with an iPhone's "System Haptics". It takes the VIBRATE permission,
//   which nobody is asked for.
// ###########################################################################################
internal sealed class AndroidTapFeedback(Context context)
{
    private const long PlainMilliseconds = 70;

    private readonly AudioManager? audio = context.GetSystemService(Context.AudioService) as AudioManager;
    private readonly Vibrator? vibrator = context.GetSystemService(Java.Lang.Class.FromType(typeof(Vibrator)))?.JavaCast<Vibrator>();

    public void Give(bool sound, bool vibration)
    {
        if (sound)
            this.audio?.PlaySoundEffect(SoundEffect.KeyClick, -1);

        if (vibration)
            this.Vibrate();
    }

    private void Vibrate()
    {
        if (this.vibrator is not { } vibrator)
            return;

        VibrationEffect? effect = TapFeedback.MakesClick(AndroidTapFeedback.SaysOfClick(vibrator), vibrator.HasAmplitudeControl)
            ? VibrationEffect.CreatePredefined(VibrationEffect.EffectClick)
            : VibrationEffect.CreateOneShot(AndroidTapFeedback.PlainMilliseconds, VibrationEffect.DefaultAmplitude);

        if (OperatingSystem.IsAndroidVersionAtLeast(33))
            vibrator.Vibrate(effect!, VibrationAttributes.CreateForUsage((int)VibrationAttributesUsageType.Touch));
        else
            vibrator.Vibrate(effect!, new AudioAttributes.Builder().SetUsage(AudioUsageKind.AssistanceSonification)?.Build());
    }

    // What the phone says of its motor and the click; null where it does not know, or cannot be asked.
    private static bool? SaysOfClick(Vibrator vibrator)
    {
        if (!OperatingSystem.IsAndroidVersionAtLeast(30))
            return null;

        return vibrator.AreEffectsSupported(VibrationEffect.EffectClick) switch
        {
            [(int)VibrationEffectSupport.Yes] => true,
            [(int)VibrationEffectSupport.No] => false,
            _ => null,
        };
    }
}
