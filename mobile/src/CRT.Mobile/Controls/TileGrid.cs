using Avalonia;
using Avalonia.Controls;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Controls;

// ###########################################################################################
// A board's schematics side by side, as many a row as fit (Logic/WideScreen.TileColumns): one a
// row on an upright iPhone, as before, and on an iPad's wide screen two to four, each as wide as
// its share of the row. A row is as high as its highest tile.
// ###########################################################################################
public sealed class TileGrid : Panel
{
    protected override Size MeasureOverride(Size availableSize)
    {
        int columns = WideScreen.TileColumns(availableSize.Width);
        double tileWidth = availableSize.Width / columns;
        double height = 0;
        double widest = 0;

        foreach (Control[] row in this.Rows(columns))
        {
            double rowHeight = 0;

            foreach (Control tile in row)
            {
                tile.Measure(new Size(tileWidth, double.PositiveInfinity));
                rowHeight = Math.Max(rowHeight, tile.DesiredSize.Height);
                widest = Math.Max(widest, tile.DesiredSize.Width);
            }

            height += rowHeight;
        }

        return new Size(double.IsFinite(availableSize.Width) ? availableSize.Width : widest * columns, height);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        int columns = WideScreen.TileColumns(finalSize.Width);
        double tileWidth = finalSize.Width / columns;
        double y = 0;

        foreach (Control[] row in this.Rows(columns))
        {
            double rowHeight = row.Max(tile => tile.DesiredSize.Height);

            for (int i = 0; i < row.Length; i++)
                row[i].Arrange(new Rect(i * tileWidth, y, tileWidth, rowHeight));

            y += rowHeight;
        }

        return finalSize;
    }

    private IEnumerable<Control[]> Rows(int columns) => this.Children.Chunk(columns);
}
