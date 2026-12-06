using System;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Controls;
using Handlers.Collections;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // CollectionWindow.Replay.cs - A DEEP CAPTURE OF THE COLLECTION REPLAYED (owner request, 2026-12-03), in a window of its own over this
    // one (CollectionReplayWindow) - one for them all. Its recording is read and decoded off the UI thread, under "please wait" (some
    // 0.2 s of 1.4 million points). "Set view as thumbnail" there draws the capture's picture anew, by the view on the screen, with its
    // settings (CollectionStore.ReplacePicture): a change its shared page gets with the next "Update share".
    // ###########################################################################################
    public partial class CollectionWindow
    {
        internal const string RecordingGone = "The deep capture's recording is no longer on this computer - its picture is shown.";

        internal const string ThumbnailSet = "The picture is drawn by that view now.";

        internal const string ThumbnailSetShared = ThumbnailSet + " \"Update share\" shows it on the page too.";

        internal const string ThumbnailNotSet = "The picture could not be drawn by that view - see \"Errors and warnings\" on the \"Configuration\" tab.";

        internal const string WaitForTheShareToSetView = "Wait for the server to answer - the picture is changed once it has.";

        private CollectionReplayWindow? thisReplayWindow;

        // The window the captures are replayed in, when one is open.
        internal CollectionReplayWindow? ReplayWindowForTests => this.thisReplayWindow;

        // ###########################################################################################
        // The capture replayed - false when it is none, or its recording cannot be read: its picture is shown then.
        // ###########################################################################################
        internal async Task<bool> ReplayAsync(string sha256)
        {
            if (this.thisHost is not { } host || this.CaptureOf(sha256) is not { IsDeep: true, RecordingSha256: { } recording } capture)
                return false;

            string path = host.Store.RecordingPath(this.thisLocalId, recording);
            string reason = string.Empty;

            WaitResult<DeepTrace?> read = await BusyOverlay.RunAsync(
                this, "Reading the deep capture", _ => Task.Run(() => RecordingTrace.ReadFile(path, out reason)));

            if (read.IsTimedOut || read.Value is not { } trace)
            {
                Logger.Warning($"Could not read the deep capture [{path}] - [{reason}]");
                this.Say(CollectionWindow.RecordingGone);
                return false;
            }

            // Deleted, or the window closed, as it was read.
            if (this.CaptureOf(sha256) is null || this.thisClosed)
                return true;

            CollectionReplayWindow window = this.thisReplayWindow ?? this.OpenReplayWindow(host);
            window.Play(recording, CollectionWindow.WhereOf(capture), CollectionSharing.ComponentLineOf(capture) + CollectionWindow.PinLineOf(capture), trace, capture.RecordingView);
            window.Activate();
            return true;
        }

        private CollectionReplayWindow OpenReplayWindow(CollectionWindowHost host)
        {
            var window = new CollectionReplayWindow();

            window.UsePlace(host.ReplayPlace?.Invoke(), host.RememberReplayPlace);
            window.ThumbnailWanted += async (view, settings) =>
                await HandlerGuard.RunAsync(() => this.SetThumbnailViewAsync(window, view, settings), window.Say);
            window.Closed += (_, _) => this.thisReplayWindow = null;

            this.thisReplayWindow = window;

            if (this.ShowReplayOverrideForTests is { } show)
                show(window);
            else
                window.Show(this);

            return window;
        }

        // Stands in for showing the window in a test. Null in the app.
        internal Action<CollectionReplayWindow>? ShowReplayOverrideForTests { get; set; }

        // " - pin <b>12</b> - <b>/RAS</b>", nothing for a capture of no pin.
        private static string PinLineOf(LocalCapture capture) =>
            capture.Pin is not { } pin ? string.Empty
            : $" - pin <b>{pin}</b>" + (capture.SignalName is { } signal ? $" - <b>{signal}</b>" : string.Empty);

        // ###########################################################################################
        // The capture replayed pictured by `view`. Not while the collection is being shared: the share sends the files as they are.
        // ###########################################################################################
        internal async Task SetThumbnailViewAsync(CollectionReplayWindow window, string view, ScopeSettingsReading settings)
        {
            if (this.thisHost is not { } host || window.Replay.Trace is not { } trace)
                return;

            if (this.thisBusy)
            {
                window.Say(CollectionWindow.WaitForTheShareToSetView);
                return;
            }

            this.SaveEdits();

            if (this.Collection?.Captures.FirstOrDefault(capture => capture.RecordingSha256 == window.RecordingSha256) is not { Sha256: { } sha256 })
            {
                window.Say(CollectionWindow.ThumbnailNotSet);
                return;
            }

            WaitResult<LocalCollection?> drawn = await BusyOverlay.RunAsync(window, "Drawing the picture", _ => Task.Run(() =>
                host.Store.ReplacePicture(
                    this.thisLocalId, sha256, RecordingPicture.PngOf(trace, view), capture => CollectionCaptures.WithView(capture, view, settings))));

            LocalCollection? changed = drawn.IsTimedOut ? await drawn.Work : drawn.Value;

            if (changed is null)
            {
                window.Say(CollectionWindow.ThumbnailNotSet);
                return;
            }

            this.Show(changed);
            host.Changed();
            window.Say(changed.IsOnline ? CollectionWindow.ThumbnailSetShared : CollectionWindow.ThumbnailSet);
        }

        // A capture gone takes its replay with it.
        private void FollowInReplay(LocalCollection collection)
        {
            if (this.thisReplayWindow is { } window && !collection.Captures.Any(capture => capture.RecordingSha256 == window.RecordingSha256))
                window.Close();
        }

        private LocalCapture? CaptureOf(string sha256) => this.Collection?.Captures.FirstOrDefault(capture => capture.Sha256 == sha256);
    }
}
