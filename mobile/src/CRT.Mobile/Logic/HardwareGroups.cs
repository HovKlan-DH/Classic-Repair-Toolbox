using CRT.Mobile.Data;

namespace CRT.Mobile.Logic;

public sealed record HardwareGroup(string Name, IReadOnlyList<BoardListing> Boards);

// ###########################################################################################
// THE HARDWARE LIST: every hardware name once, in the order the main file first lists it, each
// with its boards in list order. Names are trimmed, and a row with no hardware name belongs to
// the row above's - as the desktop CRT reads the list (CRT.Data's MainFileListing.Rows).
// ###########################################################################################
internal static class HardwareGroups
{
    public static IReadOnlyList<HardwareGroup> From(IEnumerable<BoardListing> rows)
    {
        var order = new List<string>();
        var boards = new Dictionary<string, List<BoardListing>>(StringComparer.Ordinal);
        string lastHardware = string.Empty;

        foreach (BoardListing row in rows)
        {
            string hardware = row.HardwareName.Trim();

            if (hardware.Length > 0)
                lastHardware = hardware;
            else
                hardware = lastHardware;

            if (!boards.TryGetValue(hardware, out List<BoardListing>? list))
            {
                boards[hardware] = list = [];
                order.Add(hardware);
            }

            list.Add(row);
        }

        return order.Select(name => new HardwareGroup(name, boards[name])).ToList();
    }
}
