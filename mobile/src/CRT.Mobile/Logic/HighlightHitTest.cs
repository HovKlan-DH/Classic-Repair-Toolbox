using Avalonia;
using CRT.Mobile.Data;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// WHICH COMPONENT A TAP ON A SCHEMATIC MEANT. A rectangle holding the point wins, the smallest
// first (a chip's pin label inside the chip's outline). Failing that, the nearest rectangle
// within `reach` image pixels - a fingertip is wider than a resistor at most zoom levels.
// ###########################################################################################
internal static class HighlightHitTest
{
    public static string? LabelAt(IEnumerable<HighlightRow> highlights, Point point, double reach)
    {
        HighlightRow? best = null;
        double bestArea = double.MaxValue;
        double bestDistance = double.MaxValue;

        foreach (HighlightRow highlight in highlights)
        {
            Rect rect = HighlightHitTest.RectOf(highlight);
            double area = rect.Width * rect.Height;

            if (rect.Contains(point))
            {
                if (bestDistance > 0 || area < bestArea)
                {
                    best = highlight;
                    bestArea = area;
                    bestDistance = 0;
                }

                continue;
            }

            double distance = HighlightHitTest.DistanceTo(rect, point);

            if (distance <= reach && distance < bestDistance)
            {
                best = highlight;
                bestArea = area;
                bestDistance = distance;
            }
        }

        return best?.BoardLabel;
    }

    // A rectangle drawn right-to-left or bottom-up is still the same rectangle.
    public static Rect RectOf(HighlightRow highlight) => new(
        Math.Min(highlight.X, highlight.X + highlight.Width),
        Math.Min(highlight.Y, highlight.Y + highlight.Height),
        Math.Abs(highlight.Width),
        Math.Abs(highlight.Height));

    // 0 inside the rectangle.
    public static double DistanceTo(Rect rect, Point point)
    {
        double dx = Math.Max(Math.Max(rect.Left - point.X, 0), point.X - rect.Right);
        double dy = Math.Max(Math.Max(rect.Top - point.Y, 0), point.Y - rect.Bottom);

        return Math.Sqrt((dx * dx) + (dy * dy));
    }
}
