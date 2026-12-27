using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The question "Capture from oscilloscope pin-by-pin" asks as it closes with captures waiting to be set as baselines
// (CapturesWaitingWindow; BaselineCaptureWindow.Waiting.cs). Its two answers are labelled in code, so ButtonColourTests - the markup's
// - cannot tell which says what: each carries the color of what it does here (a third code review, 2026-12-11). Enter and Escape
// both cancel, as "Throw them away" cannot be taken back - DiscardDraftWindowTests' rule.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class CapturesWaitingWindowTests
{
    [Fact]
    public void Setting_them_is_green_throwing_them_away_red_and_cancel_plain()
    {
        UiTest.Run(() =>
        {
            var window = new CapturesWaitingWindow();
            window.Initialize(2);

            Button set = window.FindControl<Button>("SetButton")!;
            Button throwAway = window.FindControl<Button>("ThrowAwayButton")!;

            Assert.Equal(ComponentPaneWording.CapturesWaitingSet(2), set.Content);
            Assert.Contains("Accept", set.Classes);
            Assert.DoesNotContain("Danger", set.Classes);

            Assert.Equal(ComponentPaneWording.CapturesWaitingThrowAway(2), throwAway.Content);
            Assert.Contains("Danger", throwAway.Classes);
            Assert.DoesNotContain("Accept", throwAway.Classes);
        });
    }

    [Theory]
    [InlineData(Key.Enter, PhysicalKey.Enter)]
    [InlineData(Key.Escape, PhysicalKey.Escape)]
    public async Task Enter_and_Escape_cancel_whatever_has_the_focus(Key key, PhysicalKey physicalKey)
    {
        await UiTest.RunAsync(async () =>
        {
            var owner = new Window { Width = 600, Height = 400 };
            owner.Show();
            var window = new CapturesWaitingWindow();
            window.Initialize(1);

            Task<CapturesWaitingChoice?> answer = window.ShowDialog<CapturesWaitingChoice?>(owner);
            window.FindControl<Button>("ThrowAwayButton")!.Focus();
            window.KeyPress(key, RawInputModifiers.None, physicalKey, keySymbol: null);

            Assert.Equal(CapturesWaitingChoice.Cancel, await answer);
            owner.Close();
        });
    }
}
