using System.Collections.Generic;
using System.Linq;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // A LINE OF WORDS WITH ITS BUTTONS BESIDE IT, OR UNDER IT WHERE BESIDE THEY WOULD SQUEEZE THE WORDS (2026-11-25, found
    // looking for what else was out of reach after the owner's report of the "Maintainer" tab's sign-in on Linux): the
    // "Contribute" tab's top line - "Contribute", what the tab is for, then "My drafts", "My submissions" and "Add a new
    // board" beside it. On CRT's narrowest window the buttons left the words some 120 wide; they ran to a dozen lines and
    // pushed the whole workspace below the window. And the component info window's title with "Capture new baseline" and
    // "Edit component" beside it (owner report, 2026-12-10, CRT's first launch on a Mac: at the popup's first size the two
    // buttons left the title some 15 px, one letter a line). Beside the words while that leaves them their least width,
    // else under them - and, by the same rule, the popup's "Collect captures into" over its drop-down where beside it the
    // drop-down would have less than its least (code review, 2026-12-10). The controls are moved by
    // Handlers.Theming.BesideOrUnder.
    // ###########################################################################################
    public static class TopLineGeometry
    {
        // The least room the "Contribute" tab's words keep beside its buttons - about one line of its top sentence.
        public const double LeastTextWidth = 320;

        // Whether the buttons, `buttonsWidth` wide, go under words that keep `leastTextWidth` beside them, in a row
        // `rowWidth` wide with `gap` between the two. A row not laid out yet (no width) keeps them beside, and so does a row
        // with no button shown, however narrow (code review, 2026-12-10: the component info window's empty panel went under
        // its title on a narrow column, its top margin a blank band there).
        public static bool ButtonsGoUnder(double rowWidth, double buttonsWidth, double gap, double leastTextWidth)
        {
            if (!(rowWidth > 0) || !(buttonsWidth > 0))
            {
                return false;
            }

            return rowWidth - buttonsWidth - gap < leastTextWidth;
        }

        // How wide buttons side by side are - each one's width, `spacing` between two; none is nothing. Asked of the
        // buttons themselves, never of the panel holding them, which is as narrow as its row once they have gone under it.
        public static double WidthOfRow(IReadOnlyCollection<double> widths, double spacing) =>
            widths.Count == 0 ? 0 : widths.Sum() + (spacing * (widths.Count - 1));
    }
}
