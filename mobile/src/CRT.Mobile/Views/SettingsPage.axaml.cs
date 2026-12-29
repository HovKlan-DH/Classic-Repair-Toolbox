using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Input;
using CRT.Mobile.Logic;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

public partial class SettingsPage : ContentPage
{
    // How far from the link's words a finger still opens it: the words are 12 points high, a
    // fingertip several times that.
    private const double LinkReach = 8;

    public SettingsPage()
    {
        this.InitializeComponent();
        this.UsageText.Tapped += this.OnUsageTextTapped;
    }

    // ###########################################################################################
    // "Fun facts" in the text under the usage switch opens its page (owner request, 2026-12-15:
    // "embedded in the text", as the desktop's is). Avalonia 12.2.1 has no link inside a
    // TextBlock's text, so the tap is laid on the text's own layout: on the link's words, on
    // whichever lines they wrap to, or within LinkReach of them. A tap elsewhere on the text does
    // nothing.
    // ###########################################################################################
    private void OnUsageTextTapped(object? sender, TappedEventArgs e)
    {
        if (this.DataContext is not SettingsViewModel settings || !SettingsPage.IsNear(this.UsageText, this.FunFactsLink, e.GetPosition(this.UsageText)))
            return;

        e.Handled = true;
        TapFeedback.Give(this.UsageText);
        settings.FunFacts.OpenCommand.Execute(null);
    }

    private static bool IsNear(TextBlock text, Run link, Point at)
    {
        int start = 0;

        foreach (Inline inline in text.Inlines ?? [])
        {
            if (inline == link)
                break;

            start += ((Run)inline).Text?.Length ?? 0;
        }

        var origin = new Vector(text.Padding.Left, text.Padding.Top);
        return text.TextLayout.HitTestTextRange(start, link.Text?.Length ?? 0)
            .Any(words => words.Translate(origin).Inflate(SettingsPage.LinkReach).Contains(at));
    }
}
