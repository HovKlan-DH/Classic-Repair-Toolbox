using System.Globalization;
using Avalonia.Media;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// HOW A SCHEMATIC'S COMPONENT RECTANGLES ARE COLOURED - read as the desktop CRT reads them
// (CRT.App's RectGeometry.ParseColorOrDefault and ParseOpacityOrDefault, and the defaults its
// Schematics tab passes them): IndianRed at 20% when the schematic says nothing usable.
// ###########################################################################################
internal static class HighlightStyle
{
    public static readonly Color DefaultColor = Colors.IndianRed;

    public const double DefaultOpacity = 0.20;

    // "Red", "DodgerBlue", "#FF8800" - any colour Avalonia can parse.
    public static Color ColorOf(string? text) => HighlightStyle.ColorOf(text, HighlightStyle.DefaultColor);

    public static Color ColorOf(string? text, Color fallback) =>
        !string.IsNullOrWhiteSpace(text) && Color.TryParse(text.Trim(), out Color color) ? color : fallback;

    // "30%", "0.3" and "30" are all 30%: a percent sign, or a number above 1, is a percentage.
    public static double OpacityOf(string? text) => HighlightStyle.OpacityOf(text, HighlightStyle.DefaultOpacity);

    public static double OpacityOf(string? text, double fallback)
    {
        if (string.IsNullOrWhiteSpace(text))
            return fallback;

        string number = text.Trim();
        bool isPercent = number.EndsWith('%');

        if (isPercent)
            number = number[..^1].Trim();

        if (!double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            return fallback;

        if (isPercent || value > 1.0)
            value /= 100.0;

        return Math.Clamp(value, 0.0, 1.0);
    }
}
