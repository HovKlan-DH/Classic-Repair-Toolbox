using Avalonia.Controls;
using CRT.Mobile.Logic;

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
}
