using Avalonia;
using Avalonia.Controls;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // WHAT "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" AND ITS VIRTUAL OSCILLOSCOPE CAPTURE FOR (BaselineCaptureWindow) - since 2026-12-06
    // two hosts (owner request: "Clicking "Capture into collection" should call the "virtual oscilloscope"", and "When it is called from
    // the component info window via "Capture new baseline", then it should work as when called from "Capture from oscilloscope
    // pin-by-pin" ... but if it is called via the "Capture into collection", then it should not show the current and active baseline"):
    //
    //   - THE COMPONENT PANE (ComponentPane.CaptureHost.cs): the component's pins and baselines in the draft, every capture the pin's
    //     baseline there once set as it (BaselineCaptureWindow.Waiting.cs) - its current and active baseline beside the screen. From the
    //     page, or - the component info window's
    //     "Capture new baseline for pin [15]" (owner request, 2026-12-08: "its own individual window, that can be called from multiple
    //     places") - the virtual oscilloscope alone over that window, the page never shown (ComponentPane.OpenVirtualScopeOn,
    //     BaselineCaptureWindow.OpenAloneOver).
    //   - A COLLECTION (CollectionCaptureHost): the component info window's image shown - ONE pin, captured as often as wanted, each
    //     capture added to the collection picked for the board (owner decision, asked: "Only the image shown"). No baseline beside the
    //     screen, no pins to go round - and the page is never shown: the virtual oscilloscope alone is (IsForCollection).
    //
    // The window reaches its host through this alone, and the oscilloscope through the host's Scope.
    // ###########################################################################################
    internal interface IBaselineCaptureHost
    {
        // The oscilloscope - the "Oscilloscope" tab's. Null: nothing is captured.
        IBaselineScope? Scope { get; }

        // A collection's capturing (CollectionCaptureHost), whose name is said over the screen - null for the draft's.
        string? CollectionName { get; }

        string ShownLabel { get; }

        // "Component: U27 | AND | 74LS08", as the pane's headline - or the component info window's title.
        string ShownTitle { get; }

        string ShownRegion { get; }

        bool BoardHasRegions { get; }

        // The baselines the lines are of - a collection's, its latest capture alone.
        IReadOnlyList<ComponentPaneBaselineRow> BaselineRows { get; }

        // What the expected reading box offers.
        IEnumerable<string> ExpectedReadingChoices { get; }

        // "ENTER to start each capture" and "Capture as" as last left - kept from one opening to the next.
        bool EnterToCapture { get; set; }

        // "Say the pins out loud" - the round's pins said, not the long beep (CaptureVoice).
        bool SaysPins { get; set; }

        bool CaptureDeep { get; set; }

        // Where the virtual oscilloscope was left, and how to remember it - none in a test.
        Func<WindowPlace?>? RunWindowPlace { get; }

        Action<WindowPlace>? RememberRunWindowPlace { get; }

        // The window the page and the virtual oscilloscope open over - null when the host stands in none.
        Window? OwnerWindow { get; }

        // For a test: the screen of that window - its working area and scaling - in place of the headless platform's one large screen.
        (PixelRect WorkingArea, double Scaling)? CaptureWindowScreenForTests { get; }

        // The pins to go round - a collection's, the pin of its image shown.
        IReadOnlyList<BaselineRunPin> RunPins();

        // The component's case drawn on the page.
        void ShowCaseOn(PinoutDrawing drawing);

        // Where the picture of `entry` lies on this machine - its recording, to be drawn, when that is here - or null.
        string? ResolvePictureOf(ComponentImageEntry entry);

        // The page's fields of the baseline shown into the draft - nothing for a collection, which has none.
        void CommitBaselineEdits();

        // The oscilloscope's screen and what it is set to, kept for the moment until it is put in - null with `sayProblem` told why.
        Task<BaselineScopeCapture?> TakeCaptureAsync(StyledElement anchor, Action<string?> sayProblem);

        // A deep capture kept as a recording for that moment, with what a pin of that `direction` reads as.
        Task<BaselineScopeCapture?> KeepDeepCaptureAsync(DeepTrace trace, string? direction, Action<string?> sayProblem);

        // ###########################################################################################
        // `capture` put in - into `row`, or a new baseline of `pin` named `signal` - under `anchor`'s "please wait": the file it is known
        // by now, or null with `sayProblem` told why (the caller lets the capture go then).
        // ###########################################################################################
        Task<string?> PutCaptureAsync(
            StyledElement anchor,
            BaselineScopeCapture capture,
            ComponentPaneBaselineRow? row,
            string pin,
            string signal,
            string machineState,
            Action<string?> sayProblem);

        // "Set view as baseline" (or, a collection's, "Set view as thumbnail"): `row`'s picture drawn by `view`, its settings that view's.
        void SetThumbnailView(ComponentPaneBaselineRow row, string view, ScopeSettingsReading settings, DeepTrace? trace, Action<string?> sayProblem);
    }

    // The screen captured - or the deep capture, as a recording, with what the pin reads as and the view chosen for its picture -
    // where it waits, and what the oscilloscope was set to.
    internal sealed record BaselineScopeCapture(
        string Path, ScopeSettingsReading Settings, DeepTrace? Trace = null, string? Reading = null, string ThumbnailView = "");

    // ###########################################################################################
    // A CAPTURE KEPT FOR THE MOMENT UNTIL IT IS PUT IN - by either host. In the user's OWN app data folder
    // (AppConfig.ScopeCaptureWaitFolder, never the shared temporary one, where another account could swap it), gone once it is in or
    // let go of.
    // ###########################################################################################
    internal static class ScopeCaptureFiles
    {
        // ###########################################################################################
        // The oscilloscope's screen and what it is set to, read right after it, under `anchor`'s "please wait". Null, with `sayProblem`
        // told why, when nothing came. `written`: told where it waits, for a test.
        // ###########################################################################################
        internal static async Task<BaselineScopeCapture?> TakeAsync(
            IBaselineScope scope, StyledElement anchor, Action<string?> sayProblem, Action<string>? written)
        {
            ArgumentNullException.ThrowIfNull(scope);
            ArgumentNullException.ThrowIfNull(anchor);
            ArgumentNullException.ThrowIfNull(sayProblem);

            (byte[]? png, ScopeSettingsReading settings) = await BusyOverlay.RunLocalAsync(anchor, CrtWaitWording.CapturingOscilloscope, async () =>
            {
                byte[]? screen = await scope.CaptureAsync(CancellationToken.None);
                ScopeSettingsReading read = screen is { Length: > 0 }
                    ? await scope.ReadSettingsAsync(CancellationToken.None)
                    : new ScopeSettingsReading(null, null, null);

                return (screen, read);
            });

            if (png is not { Length: > 0 })
            {
                sayProblem(ComponentPaneWording.CaptureFailed);
                return null;
            }

            string path = Path.Combine(AppConfig.ScopeCaptureWaitFolder, $"{Guid.NewGuid():N}.png");

            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                await File.WriteAllBytesAsync(path, png);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Warning($"Could not keep the scope capture at [{path}] - [{ex.Message}]");
                sayProblem(ComponentPaneWording.CaptureFailed);
                return null;
            }

            written?.Invoke(path);
            return new BaselineScopeCapture(path, settings);
        }

        // ###########################################################################################
        // A deep capture kept as a recording, with what the pin of that `direction` reads as. Null, with `sayProblem` told why, when it
        // could not be written.
        // ###########################################################################################
        internal static async Task<BaselineScopeCapture?> KeepDeepAsync(
            DeepTrace trace, string? direction, Action<string?> sayProblem, Action<string>? written)
        {
            ArgumentNullException.ThrowIfNull(trace);
            ArgumentNullException.ThrowIfNull(sayProblem);

            string path = Path.Combine(AppConfig.ScopeCaptureWaitFolder, $"{Guid.NewGuid():N}{OscilloscopeRecording.Extension}");
            string reading;

            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                (byte[] file, reading) = await Task.Run(() => (RecordingTrace.Write(trace), PinReadingWords.Of(trace, direction)));
                await File.WriteAllBytesAsync(path, file);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
            {
                Logger.Warning($"Could not keep the deep capture at [{path}] - [{ex.Message}]");
                sayProblem(ComponentPaneWording.CaptureFailed);
                return null;
            }

            written?.Invoke(path);
            return new BaselineScopeCapture(
                path,
                new ScopeSettingsReading(trace.Settings.SecondsPerDivision, trace.Channel.VoltsPerDivision, trace.Settings.TriggerLevel),
                trace,
                reading);
        }

        // A capture kept in the user's own folder, gone once it is put in or let go of.
        internal static void Delete(string path)
        {
            try
            {
                File.Delete(path);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Warning($"Could not remove the scope capture [{path}] - [{ex.Message}]");
            }
        }
    }
}
