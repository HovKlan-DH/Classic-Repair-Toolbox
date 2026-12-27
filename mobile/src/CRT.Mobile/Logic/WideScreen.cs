namespace CRT.Mobile.Logic;

// ###########################################################################################
// THE IPAD'S WIDE SCREEN (version 1.1.0; owner request, 2026-12-16: "What will it take to have
// this released for iPads also?", then the pages seen in the iPad simulators). Laid out for a
// phone's width, the pages stretched over an iPad's: rows 1,300 points wide on a 13" iPad turned
// sideways, a licence's lines some 200 characters long, and a board's schematics one under another
// with a small picture in the middle of each.
//
// Every rule goes by the window's size, never by the device: on iPadOS 26 a window can be any size
// from a phone's to the whole screen, beside other apps' windows. The schematic turned sideways
// keeps the phone's rule on an iPad too - the picture alone, on the whole screen (owner request,
// 2026-12-16: "In this mode it is more focused on the schematic image"; a panel beside it, with
// the bar kept, was tried and taken out).
// ###########################################################################################
public static class WideScreen
{
    // The widest a page's rows and words go - in the middle of a wider window (Themes/Styles.axaml's
    // .column, the first page's title card): UIKit's readable width, some 80 characters a line, as
    // an iPad's own Settings and Mail keep to. On every iPhone, upright or sideways, a page less its
    // sides of 16 points is narrower, and nothing changes.
    public const double ColumnWidth = 672;

    // The narrowest a schematic's tile on the board page is made (Controls/TileGrid): one a row on
    // an iPhone upright (440 points at the most), two on an iPhone sideways and an iPad mini
    // upright, three or four on larger iPads.
    public const double MinTileWidth = 320;

    public static int TileColumns(double width) =>
        double.IsFinite(width) && width >= WideScreen.MinTileWidth ? (int)(width / WideScreen.MinTileWidth) : 1;
}
