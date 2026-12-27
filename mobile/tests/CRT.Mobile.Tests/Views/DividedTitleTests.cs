using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Media;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

public sealed class DividedTitleTests
{
    // "Do not have the "|" dividers bold" (owner request, 2026-12-11).
    [Fact]
    public void A_titles_dividers_are_in_normal_weight_and_its_parts_in_the_titles_own()
    {
        UiTest.Run(() =>
        {
            var title = new TextBlock { FontWeight = FontWeight.SemiBold };

            DividedTitle.SetText(title, "U32 | Phase detector | 4044");

            InlineCollection inlines = title.Inlines!;
            Run[] runs = inlines.OfType<Run>().ToArray();
            Assert.Equal(["U32", " | ", "Phase detector", " | ", "4044"], runs.Select(run => run.Text));
            Assert.Equal([false, true, false, true, false], runs.Select(run => run.IsSet(TextElement.FontWeightProperty)));
            Assert.All(runs.Where(run => run.Text == DividedTitle.Divider), run => Assert.Equal(FontWeight.Normal, run.FontWeight));
            Assert.Equal("U32 | Phase detector | 4044", inlines.Text);

            DividedTitle.SetText(title, "U7");
            Assert.Equal("U7", Assert.Single(title.Inlines!.OfType<Run>()).Text);
        });
    }
}
