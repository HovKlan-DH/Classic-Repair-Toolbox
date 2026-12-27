using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Controls.Templates;
using Avalonia.Layout;
using Avalonia.Media;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Views;

// ###########################################################################################
// A LINE OF THE CHANGELOG ON THE ABOUT PAGE (Logic/Changelog), drawn as the desktop CRT draws its
// changelog (its Handlers/Theme/MarkdownRenderer), at the phone's size: a version's heading with a
// thin line under it, a list's items indented a step a level with a disc, a circle and then a square
// for their bullets, inline code in a monospace font on a faint ground, a link in the link colour,
// underlined, and an alert with a bar down its left and its title in its colour.
//
// Every colour is a theme resource (Changelog_* and Link_Fg in Themes/Resources.axaml, the
// desktop's), bound to the line's own resources, so the theme can change under it.
// ###########################################################################################
public sealed class ChangelogLineTemplate : IDataTemplate
{
    public static readonly IReadOnlyList<string> Bullets = ["•", "◦", "▪"];

    public const string CodeBackgroundKey = "Changelog_Code_Bg";
    public const string HeadingLineKey = "Changelog_HeadingLine";
    public const string QuoteBarKey = "Changelog_Quote_Bar";
    public const string QuoteTextKey = "Changelog_Quote_Fg";
    public const string LinkKey = "Link_Fg";

    private const string MonospaceFamily = "Menlo,Consolas,monospace";
    private const double ListIndent = 18;

    public static string AlertKey(string kind) => $"Changelog_Alert_{kind}";

    public bool Match(object? data) => data is ChangelogLine;

    public Control? Build(object? param) => param is ChangelogLine line ? ChangelogLineTemplate.Build(line) : null;

    internal static Control Build(ChangelogLine line) => line.Kind switch
    {
        ChangelogLineKind.Version or ChangelogLineKind.Heading => ChangelogLineTemplate.Heading(line),
        ChangelogLineKind.Item => ChangelogLineTemplate.Item(line),
        ChangelogLineKind.Note => ChangelogLineTemplate.Note(line),
        _ => ChangelogLineTemplate.Text(line.Spans, new Thickness(0, 4, 0, 0)),
    };

    // "Version 1.0.0-alpha.1, 2026-December-11", the number bold - any other heading all bold.
    private static Control Heading(ChangelogLine line)
    {
        TextBlock text = ChangelogLineTemplate.Text(line.Spans, default);
        text.FontSize = 16;

        if (line.Kind == ChangelogLineKind.Heading)
            text.FontWeight = FontWeight.Bold;

        var underlined = new Border
        {
            Child = text,
            BorderThickness = new Thickness(0, 0, 0, 1),
            Padding = new Thickness(0, 0, 0, 4),
            Margin = new Thickness(0, 12, 0, 6),
        };
        ChangelogLineTemplate.BindBrush(underlined, Border.BorderBrushProperty, ChangelogLineTemplate.HeadingLineKey);
        return underlined;
    }

    // The bullet in a column of its own, so the text wraps under itself, never under the bullet.
    private static Control Item(ChangelogLine line)
    {
        var bullet = new TextBlock
        {
            Text = ChangelogLineTemplate.Bullets[Math.Min(line.Level, ChangelogLineTemplate.Bullets.Count - 1)],
            HorizontalAlignment = HorizontalAlignment.Center,
        };
        TextBlock text = ChangelogLineTemplate.Text(line.Spans, default);
        Grid.SetColumn(text, 1);

        return new Grid
        {
            ColumnDefinitions = new ColumnDefinitions($"{ChangelogLineTemplate.ListIndent},*"),
            Margin = new Thickness(line.Level * ChangelogLineTemplate.ListIndent, 2, 0, 2),
            Children = { bullet, text },
        };
    }

    // GitHub's alert - its kind's title over its text, a bar of its colour down the left - or a
    // plain quote, its bar and text muted.
    private static Control Note(ChangelogLine line)
    {
        var inside = new StackPanel { Spacing = 2 };
        string barKey = line.Alert is string kind ? ChangelogLineTemplate.AlertKey(kind) : ChangelogLineTemplate.QuoteBarKey;

        if (line.Alert is string alert)
        {
            var title = new TextBlock { Text = alert, FontWeight = FontWeight.SemiBold };
            ChangelogLineTemplate.BindBrush(title, TextBlock.ForegroundProperty, ChangelogLineTemplate.AlertKey(alert));
            inside.Children.Add(title);
        }

        TextBlock text = ChangelogLineTemplate.Text(line.Spans, default);

        if (line.Alert is null)
            ChangelogLineTemplate.BindBrush(text, TextBlock.ForegroundProperty, ChangelogLineTemplate.QuoteTextKey);

        inside.Children.Add(text);

        var bar = new Border
        {
            Child = inside,
            BorderThickness = new Thickness(4, 0, 0, 0),
            Padding = new Thickness(12, 2, 0, 2),
            Margin = new Thickness(0, 8, 0, 4),
        };
        ChangelogLineTemplate.BindBrush(bar, Border.BorderBrushProperty, barKey);
        return bar;
    }

    private static TextBlock Text(IReadOnlyList<ChangelogSpan> spans, Thickness margin)
    {
        var block = new TextBlock { TextWrapping = TextWrapping.Wrap, Margin = margin };
        var inlines = new InlineCollection();

        foreach (ChangelogSpan span in spans)
        {
            var run = new Run(span.Text);

            if (span.Bold)
                run.FontWeight = FontWeight.Bold;

            if (span.Code)
            {
                run.FontFamily = new FontFamily(ChangelogLineTemplate.MonospaceFamily);
                run.Bind(TextElement.BackgroundProperty, block.GetResourceObservable(ChangelogLineTemplate.CodeBackgroundKey));
            }

            if (span.Url is not null)
            {
                run.TextDecorations = TextDecorations.Underline;
                run.Bind(TextElement.ForegroundProperty, block.GetResourceObservable(ChangelogLineTemplate.LinkKey));
            }

            inlines.Add(run);
        }

        block.Inlines = inlines;
        return block;
    }

    private static void BindBrush(Control control, AvaloniaProperty property, string key) =>
        control.Bind(property, control.GetResourceObservable(key));
}
