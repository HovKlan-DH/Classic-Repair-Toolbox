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

    // *** WITH BOTH SWITCHES ON, AN ANDROID PHONE ONLY CLICKED (code review, 2026-12-29). *** Avalonia
    // gives one of the two there, so the app asks for the vibration itself - only when both are on, or
    // a tap would vibrate twice.
    [Theory]
    [InlineData(false, false, 0)]
    [InlineData(true, false, 0)]
    [InlineData(false, true, 0)]
    [InlineData(true, true, 1)]
    public void A_tap_with_both_on_vibrates_beside_the_click(bool sound, bool vibration, int times)
    {
        UiTest.Run(() =>
        {
            int vibrated = 0;
            TapFeedback.Vibrate = () => vibrated++;

            try
            {
                var tapped = new Border();
                PlatformFeedback.SetFeedbackType(tapped, TapFeedback.TypeOf(sound, vibration));
                TapFeedback.Give(tapped);
                Assert.Equal(times, vibrated);
            }
            finally
            {
                TapFeedback.Vibrate = null;
            }
        });
    }
}
