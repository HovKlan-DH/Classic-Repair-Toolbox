using System.Globalization;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// A BOARD'S DATA DATE, as the board list and the board page say it: "Data from 2026-December-1"
// (owner request, 2026-12-11: "The date should be shown in this format: 2026-December-1"). The
// board file's revisionDate is kept by hand in that form already ("2026-November-22"); one
// written another way that still reads as a date is put in it, and one that does not is shown
// as it is.
// ###########################################################################################
public static class DataDate
{
    private const string Shown = "yyyy-MMMM-d";

    private static readonly string[] Read = [Shown, "yyyy-MMM-d", "yyyy-MM-dd", "yyyy-M-d"];

    // "Data from 2026-December-1" - null for a board with no date.
    public static string? TextOf(string revisionDate)
    {
        string trimmed = revisionDate.Trim();

        if (trimmed.Length == 0)
            return null;

        string date = DateTime.TryParseExact(trimmed, DataDate.Read, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime parsed)
            ? parsed.ToString(DataDate.Shown, CultureInfo.InvariantCulture)
            : trimmed;

        return $"Data from {date}";
    }
}
