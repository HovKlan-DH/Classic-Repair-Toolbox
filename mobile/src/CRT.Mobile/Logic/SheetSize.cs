namespace CRT.Mobile.Logic;

// ###########################################################################################
// HOW TALL THE COMPONENT PANEL UNDER A SCHEMATIC IS: a share of the page, dragged by its handle
// and remembered (PhoneSettings). A share rather than points, so it suits the phone held either
// way. Never so small that the panel's heading is lost, nor so tall that the schematic is.
// ###########################################################################################
public static class SheetSize
{
    public const double Smallest = 0.15;

    public const double Largest = 0.9;

    public const double Default = 0.4;

    public static double Clamp(double share) =>
        double.IsFinite(share) ? Math.Clamp(share, SheetSize.Smallest, SheetSize.Largest) : SheetSize.Default;

    // The share a panel `height` tall takes of a page `pageHeight` tall.
    public static double ShareOf(double height, double pageHeight) =>
        pageHeight > 0 ? SheetSize.Clamp(height / pageHeight) : SheetSize.Default;
}
