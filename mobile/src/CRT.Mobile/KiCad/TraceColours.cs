using Avalonia.Media;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// HOW A PICTURE'S TRACES ARE COLOURED - THIS SIDE'S AND THE OTHER SIDE'S - the desktop CRT's
// TraceColours, its one rule for it. What the schematic's row leaves blank:
//
//   - this side's colour: the picture's highlight colour; DeepSkyBlue when that is blank too, or
//     Orange on a schematic sheet;
//   - the other side's colour: DodgerBlue;
//   - both opacities: the highlight opacity (20% when blank) plus a quarter, at most 100%.
//
// A zone is filled lighter than its copper: 65% of it, at most 38%, at least 10% (or the
// copper's own, when that is less).
// ###########################################################################################
internal readonly record struct TraceColours(Color ThisSide, double ThisSideOpacity, Color OtherSide, double OtherSideOpacity)
{
    public static readonly Color DefaultHighlight = Colors.DeepSkyBlue;
    public static readonly Color SheetBlankHighlight = Colors.Orange;
    public static readonly Color DefaultOtherSide = Colors.DodgerBlue;

    public static TraceColours Of(SchematicRow row, bool isSheet)
    {
        Color highlight = HighlightStyle.ColorOf(row.HighlightColor, isSheet ? TraceColours.SheetBlankHighlight : TraceColours.DefaultHighlight);
        double derived = Math.Clamp(HighlightStyle.OpacityOf(row.HighlightOpacity) + 0.25, 0.0, 1.0);

        return new TraceColours(
            HighlightStyle.ColorOf(row.TraceHighlightColor, highlight),
            HighlightStyle.OpacityOf(row.TraceHighlightOpacity, derived),
            HighlightStyle.ColorOf(row.OppositeTraceHighlightColor, TraceColours.DefaultOtherSide),
            HighlightStyle.OpacityOf(row.OppositeTraceHighlightOpacity, derived));
    }

    public static double ZoneFill(double opacity) => Math.Clamp(opacity * 0.65, Math.Min(0.10, opacity), 0.38);
}
