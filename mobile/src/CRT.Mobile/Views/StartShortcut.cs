#if DEBUG
using System.Globalization;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Controls;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

// ###########################################################################################
// A DEVELOPER'S SHORTCUT, IN DEBUG BUILDS ONLY: the environment variable CRT_START opens a
// board - and, when named, a schematic, a component on it, and one of its pins' baselines, its
// pictures or its files - at launch, the way a person would tap through to it:
//
//   CRT_START="Commodore/C64/250407|Board layout|U7" dotnet run --project src/CRT.Mobile.Desktop
//   CRT_START="Commodore/C64/250407|Board layout|U7|2" dotnet run --project src/CRT.Mobile.Desktop
//   CRT_START="Commodore/C64/250407|Board layout|U7|Pinout" dotnet run --project src/CRT.Mobile.Desktop
//   CRT_START="Commodore/C64/250407|Board layout|U7|Datasheet for 6510" dotnet run --project src/CRT.Mobile.Desktop
//
// A fourth part "#pins" opens the component's panel scrolled down to its pins:
//
//   CRT_START="Commodore/C64/250407|Board layout|U7|#pins" dotnet run --project src/CRT.Mobile.Desktop
//
// A third part "net:<name>" traces that KiCad net instead of choosing a component, as a tap on
// it would:
//
//   CRT_START="Commodore/C64/250407|Top (replica)|net:~{RESET}" dotnet run --project src/CRT.Mobile.Desktop
//
// A part "zoom:<times>" anywhere after the schematic zooms it to that many times the whole
// picture's size, once the picture has come, with the chosen component in the middle - or, given
// "@<x>,<y>" as fractions of the picture's width and height, that point (made for the App Store
// screenshots, owner request, 2026-12-13, as nothing can pinch in the simulator):
//
//   CRT_START="Commodore/C64/250407|Board layout|U7|zoom:3" dotnet run --project src/CRT.Mobile.Desktop
//   CRT_START="Commodore/C64/250407|Bottom (replica)|net:~{RESET}|zoom:2.5@0.73,0.4" dotnet run --project src/CRT.Mobile.Desktop
//
// "Settings" and "About" open those pages, "Feedback" the feedback page from Settings, and a
// hardware's name its list of boards:
//
//   CRT_START="About" dotnet run --project src/CRT.Mobile.Desktop
//   CRT_START="Commodore 64" dotnet run --project src/CRT.Mobile.Desktop
//
// "Settings|Delete" taps Settings' "Delete downloaded data", its popup asking first.
// "About|Privacy" unfolds About's privacy note, scrolled into view. "About|Licences" unfolds its licences, and a
// third part opens one's text:
//
//   CRT_START="About|Licences|SkiaSharp and HarfBuzzSharp" dotnet run --project src/CRT.Mobile.Desktop
//
// The iOS simulator passes on a variable prefixed SIMCTL_CHILD_, which is how a page deep in
// the app is reached there, where nothing can be tapped from the command line:
//
//   SIMCTL_CHILD_CRT_START="Commodore/C64/250407|Board layout|U7" \
//       xcrun simctl launch booted dk.classic-repair-toolbox.crt
// ###########################################################################################
internal static class StartShortcut
{
    private const string ZoomPart = "zoom:";

    // How long the schematic's picture is waited for before a zoom is given up - a large one
    // downloads in a few seconds.
    private static readonly TimeSpan PictureWait = TimeSpan.FromSeconds(60);

    // A zoom part read: "zoom:3" is 3 times the whole picture, at the chosen component (At null);
    // "zoom:2.5@0.73,0.4" at that point, in fractions of the picture's width and height. Null for
    // any other part, or a zoom that does not read.
    internal static (double Times, Point? At)? ZoomOf(string part)
    {
        if (!part.StartsWith(StartShortcut.ZoomPart, StringComparison.Ordinal))
            return null;

        string[] halves = part[StartShortcut.ZoomPart.Length..].Split('@');

        if (halves.Length > 2 || !StartShortcut.TryNumber(halves[0], out double times) || times <= 0)
            return null;

        if (halves.Length == 1)
            return (times, null);

        string[] xy = halves[1].Split(',');

        return xy.Length == 2 && StartShortcut.TryNumber(xy[0], out double x) && StartShortcut.TryNumber(xy[1], out double y)
            ? (times, new Point(x, y))
            : null;
    }

    // A finite number: NumberStyles.Float also reads "NaN" and "Infinity", which slip past "times <= 0"
    // and leave the picture drawn nowhere (code review, 2026-12-13).
    private static bool TryNumber(string text, out double number) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && double.IsFinite(number);

    public static async Task OpenAsync(HardwareListViewModel hardwareList, NavigationPage stack)
    {
        string[] given = (Environment.GetEnvironmentVariable("CRT_START") ?? string.Empty).Split('|', StringSplitOptions.TrimEntries);
        (double Times, Point? At)? zoom = given.Select(StartShortcut.ZoomOf).FirstOrDefault(z => z is not null);
        string[] parts = given.Where(part => !part.StartsWith(StartShortcut.ZoomPart, StringComparison.Ordinal)).ToArray();
        string boardId = parts.Length > 0 ? parts[0] : string.Empty;

        if (boardId.Length == 0)
            return;

        // About and the feedback are rows of the first page, as Settings is (2026-12-15).
        if (boardId == "About")
        {
            await hardwareList.OpenAboutCommand.ExecuteAsync(null);

            if (parts.Length > 1 && parts[1] == "Privacy" && stack.CurrentPage?.DataContext is AboutViewModel privacy)
            {
                privacy.TogglePrivacyCommand.Execute(null);

                // Scrolled into view once laid out: it opens below the phone's screen.
                await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
                stack.GetVisualDescendants().OfType<TextBlock>().FirstOrDefault(text => text.Name == "PrivacyText")?.BringIntoView();
            }

            if (parts.Length > 1 && parts[1] == "Licences" && stack.CurrentPage?.DataContext is AboutViewModel about)
            {
                about.ToggleLicencesCommand.Execute(null);

                if (parts.Length > 2 && about.Licences.FirstOrDefault(l => l.Name == parts[2]) is { } licence)
                    await licence.OpenCommand.ExecuteAsync(null);
            }

            return;
        }

        if (boardId == "Feedback")
        {
            await hardwareList.OpenFeedbackCommand.ExecuteAsync(null);
            return;
        }

        if (boardId == "Settings")
        {
            await hardwareList.OpenSettingsCommand.ExecuteAsync(null);

            if (parts.Length > 1 && parts[1] == "Delete" && stack.CurrentPage?.DataContext is SettingsViewModel settings)
            {
                // Once the data is counted, which the popup names - not awaited: it waits for a tap.
                for (int wait = 0; wait < 100 && !settings.DeleteDataCommand.CanExecute(null); wait++)
                    await Task.Delay(100);

                // Still nothing to delete after 10 s (an empty cache): no popup asking to delete
                // nothing, as the button itself would not ask (code review, 2026-12-15).
                if (settings.DeleteDataCommand.CanExecute(null))
                    _ = settings.DeleteDataCommand.ExecuteAsync(null);
            }

            return;
        }

        if (hardwareList.Hardware.FirstOrDefault(h => h.Name == boardId) is { } named)
        {
            await named.OpenCommand.ExecuteAsync(null);
            return;
        }

        if (hardwareList.Hardware.FirstOrDefault(h => h.Group.Boards.Any(b => b.BoardId == boardId)) is not { } hardware)
            return;

        await hardware.OpenCommand.ExecuteAsync(null);

        if (stack.CurrentPage?.DataContext is not BoardListViewModel boardList ||
            boardList.Boards.FirstOrDefault(b => b.Listing.BoardId == boardId) is not { } board)
            return;

        await board.OpenCommand.ExecuteAsync(null);

        if (parts.Length < 2 ||
            stack.CurrentPage?.DataContext is not BoardViewModel boardPage ||
            boardPage.Schematics.FirstOrDefault(s => s.Name == parts[1]) is not { } schematic)
            return;

        await schematic.OpenCommand.ExecuteAsync(null);

        if (stack.CurrentPage is not { DataContext: SchematicViewModel schematicPage } page)
            return;

        if (parts.Length > 2 && parts[2].StartsWith("net:", StringComparison.Ordinal))
            schematicPage.Trace(parts[2]["net:".Length..]);
        else if (parts.Length > 2)
            schematicPage.Select(parts[2]);

        if (zoom is { } asked)
            await StartShortcut.ZoomAsync(page, schematicPage, asked.Times, asked.At);

        if (parts.Length < 4 || parts[2].StartsWith("net:", StringComparison.Ordinal) || schematicPage.Selected is not { } panel)
            return;

        if (parts[3] == "#pins")
        {
            // Once the panel is laid out.
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            stack.GetVisualDescendants().OfType<ComponentPanelView>().FirstOrDefault()?.ScrollToPins();
        }
        else if (panel.Pins.FirstOrDefault(p => p.Pin == parts[3] && p.HasImage) is { } pin)
            await pin.OpenCommand.ExecuteAsync(null);
        else if (panel.Gallery.FirstOrDefault(p => p.Name == parts[3]) is { } picture)
            await picture.OpenCommand.ExecuteAsync(null);
        else if (panel.Files.FirstOrDefault(f => f.Name == parts[3]) is { } file)
            await file.OpenCommand.ExecuteAsync(null);
    }

    // Once the schematic's picture has come and the chosen component's panel and glide are done:
    // the picture zoomed, the point - or the component, or else the picture's middle - in the middle.
    private static async Task ZoomAsync(Page page, SchematicViewModel schematicPage, double times, Point? fraction)
    {
        DateTime giveUp = DateTime.UtcNow + StartShortcut.PictureWait;
        ZoomImage? picture = null;

        while ((picture = page.GetVisualDescendants().OfType<ZoomImage>().FirstOrDefault())?.Source is null)
        {
            if (DateTime.UtcNow > giveUp)
                return;

            await Task.Delay(100);
        }

        // The panel laid out, and the glide to the component (ZoomImage.GlideTime) over.
        await Task.Delay(500);

        if (picture.Source is not { } bitmap)
            return;

        double width = bitmap.PixelSize.Width;
        double height = bitmap.PixelSize.Height;
        Point at = fraction is { } f
            ? new Point(f.X * width, f.Y * height)
            : schematicPage.CentreOn?.Area.Center ?? new Point(width / 2, height / 2);

        picture.ZoomForStart(at, times);
    }
}
#endif
