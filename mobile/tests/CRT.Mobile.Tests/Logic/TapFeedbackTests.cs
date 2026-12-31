using Avalonia.Controls;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Logic;

public sealed class TapFeedbackTests
{
    [Theory]
    [InlineData(false, false, FeedbackType.None)]
    [InlineData(true, false, FeedbackType.Sound)]
    [InlineData(false, true, FeedbackType.Haptic)]
    [InlineData(true, true, FeedbackType.Auto)]
    public void The_two_switches_are_one_feedback_type(bool sound, bool vibration, FeedbackType type)
    {
        Assert.Equal(type, TapFeedback.TypeOf(sound, vibration));
    }

    // *** ON THE OWNER'S GALAXY A17 NEITHER SWITCH DID ANYTHING (2026-12-31), and with both on Android
    // was only ever asked for the click (code review, 2026-12-29). *** So the Android app gives both by
    // hand, each as its switch says - and Avalonia, which would give them once more on a phone that has
    // what it asks for, is told to give none.
    [Theory]
    [InlineData(false, false, "")]
    [InlineData(true, false, "click")]
    [InlineData(false, true, "vibration")]
    [InlineData(true, true, "click and vibration")]
    public void Given_by_hand_a_tap_gives_what_is_on_and_avalonia_nothing(bool sound, bool vibration, string expected)
    {
        UiTest.Run(() =>
        {
            using var given = new GivenByHand();
            var tapped = new Border();
            TapFeedback.Put(tapped, TapFeedback.TypeOf(sound, vibration));

            TapFeedback.Give(tapped);

            Assert.Equal(expected.Length == 0 ? [] : [expected], given.Taps);
            Assert.Equal(FeedbackType.None, PlatformFeedback.GetFeedbackType(tapped));
        });
    }

    // The iPhone's: Avalonia gives both.
    [Fact]
    public void Not_given_by_hand_avalonia_is_told_what_is_on()
    {
        UiTest.Run(() =>
        {
            var tapped = new Border();
            TapFeedback.Put(tapped, FeedbackType.Auto);
            Assert.Equal(FeedbackType.Auto, PlatformFeedback.GetFeedbackType(tapped));
        });
    }

    // *** EVERY ANDROID 10 PHONE GOT THE LONG VIBRATION AT EACH TAP, however good its motor (code review,
    // 2026-12-31), *** as did a later one that does not know its own: neither had said that it makes the
    // click. What a phone does say is always taken - the Galaxy A17 says no.
    [Theory]
    [InlineData(true, false, true)]
    [InlineData(false, true, false)]
    [InlineData(null, true, true)]
    [InlineData(null, false, false)]
    public void A_phone_that_does_not_say_whether_it_makes_the_click_is_judged_by_its_motors_strengths(bool? says, bool hasStrengths, bool makes)
    {
        Assert.Equal(makes, TapFeedback.MakesClick(says, hasStrengths));
    }

    // Without the permission Android ends the app at the first tap, and no build says so.
    [Fact]
    public void The_android_app_may_vibrate()
    {
        Assert.Contains("vibrator.Vibrate(", File.ReadAllText(Repository.PathOf("src/CRT.Mobile.Android/AndroidTapFeedback.cs")), StringComparison.Ordinal);
        Assert.Contains("\"android.permission.VIBRATE\"", File.ReadAllText(Repository.PathOf("src/CRT.Mobile.Android/AndroidManifest.xml")), StringComparison.Ordinal);
    }
}
