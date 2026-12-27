using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Media;

namespace CRT.Mobile.Views;

// ###########################################################################################
// A TITLE OF PARTS - "U32 | Phase detector | 4044" - with its dividers in the text's normal
// weight, not its bold (owner request, 2026-12-11: "do not have the "|" dividers bold"): the
// page titles (MainView) and the component panel's, as
//
//   <TextBlock views:DividedTitle.Text="{Binding Title}" FontWeight="SemiBold" />
// ###########################################################################################
public static class DividedTitle
{
    public const string Divider = " | ";

    public static readonly AttachedProperty<string?> TextProperty =
        AvaloniaProperty.RegisterAttached<TextBlock, string?>("Text", typeof(DividedTitle));

    static DividedTitle()
    {
        DividedTitle.TextProperty.Changed.AddClassHandler<TextBlock>((block, change) => DividedTitle.Fill(block, change.NewValue as string));
    }

    public static string? GetText(TextBlock block) => block.GetValue(DividedTitle.TextProperty);

    public static void SetText(TextBlock block, string? title) => block.SetValue(DividedTitle.TextProperty, title);

    public static void Fill(TextBlock block, string? title)
    {
        var inlines = new InlineCollection();
        string[] parts = (title ?? string.Empty).Split(DividedTitle.Divider);

        for (int i = 0; i < parts.Length; i++)
        {
            if (i > 0)
                inlines.Add(new Run(DividedTitle.Divider) { FontWeight = FontWeight.Normal });

            inlines.Add(new Run(parts[i]));
        }

        block.Inlines = inlines;
    }
}
