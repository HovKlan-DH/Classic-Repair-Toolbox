using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Handlers.Geometry;

namespace Handlers.Theming
{
    // ###########################################################################################
    // A ROW'S BUTTONS BESIDE WHAT THEY STAND NEXT TO, OR UNDER IT (TopLineGeometry.ButtonsGoUnder) - ONE WAY for every row that
    // does it (code review, 2026-12-10: the "Contribute" tab's top line and the component info window's rows each had their own,
    // measuring and spacing differently): the "Contribute" tab's top line (TabDrafts.PlaceTopButtons), the component info window's
    // title and "Collect captures into" (ComponentInfoWindow.PlaceTitleButtons, PlaceCollectionButtons).
    //
    // `grid`'s LAST column holds `buttons` beside, the column before it is the gap, and `besideOf` - what they stand next to - ends
    // before that gap. Under, the buttons span every column of row `rowUnder`, `gapUnder` above them, and besideOf takes the room
    // they leave, to the row's end. Moved between the grid's fixed cells by Grid.Row, Grid.Column and Grid.ColumnSpan, NEVER by
    // changing its definitions: Avalonia 12's Grid keeps a child's cell as last laid out (CLAUDE.md, "Their grids' rows and columns
    // are FIXED"). Their width is each visible button's and the panel's spacing, never the panel's own - a WrapPanel under a narrow
    // row reports its wrapped width, which would put them back beside - so the answer settles at once. With no button shown they
    // stay beside. True when they are under.
    // ###########################################################################################
    internal static class BesideOrUnder
    {
        public static bool Place(Grid grid, Control besideOf, Panel buttons, double leastWidth, double gapUnder, int rowUnder = 1)
        {
            int columns = grid.ColumnDefinitions.Count;
            int beside = columns - 1;
            double gap = grid.ColumnDefinitions[beside - 1].Width.Value;
            double spacing = buttons switch
            {
                StackPanel stack => stack.Spacing,
                WrapPanel wrap => wrap.ItemSpacing,
                _ => 0,
            };
            double[] widths = buttons.Children
                .Where(button => button.IsVisible)
                .Select(button => button.DesiredSize.Width)
                .ToArray();

            bool under = TopLineGeometry.ButtonsGoUnder(
                grid.Bounds.Width,
                TopLineGeometry.WidthOfRow(widths, spacing),
                gap,
                leastWidth);

            int column = Grid.GetColumn(besideOf);
            Grid.SetColumnSpan(besideOf, System.Math.Max(1, under ? columns - column : beside - 1 - column));

            Grid.SetRow(buttons, under ? rowUnder : Grid.GetRow(besideOf));
            Grid.SetColumn(buttons, under ? 0 : beside);
            Grid.SetColumnSpan(buttons, under ? columns : 1);
            buttons.Margin = under ? new Thickness(0, gapUnder, 0, 0) : default;

            return under;
        }
    }
}
