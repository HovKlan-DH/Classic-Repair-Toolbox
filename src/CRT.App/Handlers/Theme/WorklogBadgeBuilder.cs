using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using Handlers.DataHandling;
using Handlers.Geometry;

namespace Handlers.Theming
{
    // ###########################################################################################
    // The "#N" pill that marks a worklog entry on a schematic - a category-coloured badge carrying
    // the entry's id and a white disc with an open/closed padlock in it.
    //
    // ONE builder, called from both places it appears: the Schematics tab's own "Show worklogs" view
    // and the Workbooks tab's board pane. They were two separate ~45-line methods, line for line the
    // same, with a comment on each conceding the duplication and asserting the two "must look the
    // same" - which nothing enforced, and the parked-vs-anchored branch beside them had already
    // drifted once and been reported.
    //
    // Builds controls but reads no tab state, so it lives here rather than on either UserControl.
    // What the two callers genuinely differ on - the scale transform, the Tag, and the click handler
    // - they apply themselves afterwards; the Schematics tab's badges sit on a canvas carrying the
    // view matrix and cancel it out with an inverse scale, while the Workbooks pane never zooms.
    // ###########################################################################################
    public static class WorklogBadgeBuilder
    {
        // Font size of the padlock inside the white disc.
        private const double StateIconFontSize = 10.0;

        // One Hand cursor for every badge, rather than one per badge per rebuild: Cursor is
        // IDisposable and holds an HCURSOR on Win32, and these are built in bulk against controls the
        // next refresh throws away.
        private static readonly Cursor HandCursor = new(StandardCursorType.Hand);

        // ###########################################################################################
        // Builds one badge for an entry, in the given category colour.
        //
        // The disc stays WHITE rather than taking the state colour: the badge behind it is already
        // filled with the entry's category colour, and a state-coloured disc on that would put two
        // saturated colours against each other with the glyph lost between them. White separates the
        // two and lets the padlock itself carry the state.
        //
        // WHITE, OR BLACK where white would not read (2026-11-12, the theme color review): the "#N" is
        // ThemeResources.TextOn the category's color, and the disc TextOn the state's - the dark theme's
        // categories are light enough to read as a pill's text there, and took white at 2:1 to 3:1. The
        // light theme's are dark, so they keep white.
        //
        // EVERY COLOR PAINTED BY ITS THEME KEY, so the badge follows a theme switch (2026-12-14) - the category's and the
        // state's (WorklogInfoPillBuilder's keys) and the words and disc on them worked out again with them
        // (ThemeResources.PaintTextOn). Taken once, a badge kept the theme it was drawn in.
        // ###########################################################################################
        public static Border Build(WorklogEntryRecord entry)
        {
            string categoryKey = WorklogInfoPillBuilder.CategoryColorKey(entry.Category);
            string stateKey = WorklogInfoPillBuilder.StateColorKey(entry.State);

            var idText = new TextBlock
            {
                Text = $"#{entry.Id}",
                FontSize = 11,
                FontWeight = FontWeight.Bold,
                VerticalAlignment = VerticalAlignment.Center
            };

            ThemeResources.PaintTextOn(idText, TextBlock.ForegroundProperty, categoryKey, Colors.IndianRed);

            bool isResolved = WorklogManager.IsResolvedState(entry.State);

            var stateIcon = new TextBlock
            {
                Text = WorklogGlyphs.GlyphFor(isResolved),
                FontFamily = ThemeResources.ResolveFontAwesomeSolid(),
                FontSize = StateIconFontSize,

                // The padlocks are drawn taller than the font's declared ascent, so without a
                // reserved row their top pixel row falls outside the line box and is clipped - see
                // FontAwesomeGlyphMetrics. Computed rather than hardcoded, so changing the font size
                // above cannot quietly reintroduce the clipping.
                Padding = FontAwesomeGlyphMetrics.GetTopOverflowThickness(
                    WorklogGlyphs.CodepointFor(isResolved), StateIconFontSize),

                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };

            ThemeResources.Paint(stateIcon, TextBlock.ForegroundProperty, stateKey, Brushes.IndianRed);

            var statePill = new Border
            {
                Width = 16,
                Height = 16,
                CornerRadius = new CornerRadius(8),
                VerticalAlignment = VerticalAlignment.Center,
                Child = stateIcon
            };

            ThemeResources.PaintTextOn(statePill, Border.BackgroundProperty, stateKey, Colors.IndianRed);

            var content = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 4 };
            content.Children.Add(idText);
            content.Children.Add(statePill);

            var badge = new Border
            {
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(8, 3),
                Cursor = HandCursor,
                Child = content
            };

            ThemeResources.Paint(badge, Border.BackgroundProperty, categoryKey, Brushes.IndianRed);
            return badge;
        }
    }
}
