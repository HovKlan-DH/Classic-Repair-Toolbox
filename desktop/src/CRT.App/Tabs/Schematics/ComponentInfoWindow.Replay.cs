using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.VisualTree;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // A DEEP CAPTURE SHOWN AS ONE (owner request, 2026-12-08: "I want to clearly differentiate and see if the pin image I am viewing is a
    // "Deep capture" or just a normal "Image". Also, when this is a deep capture, I think I want to see the virtual scope where the large
    // image is"):
    //
    //   - THE KIND OF BASELINE THE IMAGE SHOWN IS, a badge first in the top right corner: "Deep capture" in the oscilloscope screen's look,
    //     "Image" plain (ComponentPopupContent.KindOf); none for a picture of the component, which is of no pin.
    //   - A DEEP CAPTURE WHOSE RECORDING IS ON THIS COMPUTER IS REPLAYED IN THE IMAGE'S PLACE (ScopeReplayPanel, the very replay of the
    //     virtual oscilloscope), started by the view its picture is drawn by - the picture standing until the recording is read, and in its
    //     place where it cannot be - AND PAUSED on the trace its picture shows, "Play" or a click on its screen playing it (owner request,
    //     the same day: "always start paused"). It changes nothing of the board: no "Set view as thumbnail" here - that is the "Contribute" tab's, or the
    //     virtual oscilloscope's. Its T/DIV, V/DIV and trigger level are on its screen, so the badges saying them go while it is. Up and
    //     Down turn its trigger level, numpad + and - its time per division; the wheel, a drag and a click are its own over its screen. The
    //     rest of the keys stay the window's - the digits pick a pin, Left and Right another image. ("Show larger", a window of its own,
    //     went the same day - owner request: "I think this is not required".)
    //   - A DEEP CAPTURE WHOSE RECORDING IS NOT HERE says so, "Deep capture - not downloaded" (owner request, 2026-12-08: "it must be
    //     visuzlied also in the "Deep capture" badge, that this is without deep data"), and its screen is shown as its picture as data has
    //     it - downloaded by everybody (RecordingScreen) - in the same place, LOCKED: its settings and readings on it, nothing turning,
    //     the wheel going to another image (ScopeReplayPanel.ShowStill). Nothing of it is sent to the oscilloscope.
    //   - EVERY SETTING TURNED IN IT IS SENT TO THE OSCILLOSCOPE CONNECTED while "Synchronize oscilloscope" is checked (owner requests,
    //     2026-12-08: "when I change a setting on the virtual scope, I want it to sync that change to my oscilloscope also, so it is aligned",
    //     and "only do sync the oscilloscope, for the "advanced deep capture" stuff, if it has passed the deep capture test"): what changed,
    //     by ScopeViewChange's rule - T/DIV, V/DIV and the trigger level always, what it triggers on and the 0V position only with "Test deep
    //     capture" passed on the model. Turned by that model's own steps (ScopeReplayPanel.Model), so each value is one it can be set to. The
    //     latest view wins over one not sent yet; the replay started is the oscilloscope as the image's own sync set it.
    // ###########################################################################################
    public partial class ComponentInfoWindow
    {
        // The recordings read last, by where they lie - going back and forth between two pins reads neither again.
        private const int ReplayTracesKept = 3;

        private readonly Dictionary<string, Task<DeepTrace?>> thisReplayTraces = new(StringComparer.Ordinal);

        private readonly Queue<string> thisReplayTraceOrder = new();

        // The latest ask to replay - an earlier read ending later is no replay of what is shown.
        private int thisReplayAsk;

        // The recording replayed here, or the screen shown (its file's path, its recording and view) - null for none.
        private string? thisReplayedPath;

        // The oscilloscope as the replay last set it - as it started, when it has set nothing - the view to set it to next, and the sending.
        private ScopeViewState? thisScopeSet;
        private ScopeViewState? thisScopeWanted;
        private Task thisScopeSyncing = Task.CompletedTask;

        // Whether the image's place shows the replay.
        internal bool IsReplayShownForTests => this.InfoReplay.IsVisible;

        // Each replay read, for a test to wait on - and each sending to the oscilloscope.
        internal Task ReplayShownForTests { get; private set; } = Task.CompletedTask;

        internal Task ScopeSyncingForTests => this.thisScopeSyncing;

        // The oscilloscope the replay is followed by - the "Oscilloscope" tab's; a test's stands in for it.
        internal IBaselineScope? ReplayScopeForTests { get; set; }

        private IBaselineScope? ReplayScope => this.ReplayScopeForTests ?? (this.Owner as Main)?.TabOscilloscopeControl;

        private void WireReplay()
        {
            this.InfoReplay.OffersThumbnail = false;
            this.InfoReplay.StartsPaused = true;
            this.InfoReplay.Model = () => this.ReplayScope?.Model;
            this.InfoReplay.ViewChanged += this.SyncScopeToReplay;
        }

        // ###########################################################################################
        // The image shown, `item`: its kind said, and a deep capture whose recording is here replayed in its place.
        // ###########################################################################################
        private void ShowKindAndReplay(ComponentImageItem? item)
        {
            string? kind = ComponentPopupContent.KindOf(item?.SourceEntry, recordingHere: item?.RecordingPath is not null);

            this.InfoKindBorder.IsVisible = kind is not null;
            this.InfoKindText.Text = kind ?? string.Empty;
            this.InfoKindBorder.Classes.Set(
                "DeepCapture", kind is ComponentPopupContent.DeepCaptureKind or ComponentPopupContent.DeepCaptureNotDownloadedKind);
            this.InfoKindBorder.Classes.Set("ImageKind", kind == ComponentPopupContent.ImageKind);

            this.ReplayShownForTests = this.ReplayAsync(item);
        }

        private async Task ReplayAsync(ComponentImageItem? item)
        {
            int ask = ++this.thisReplayAsk;
            string? path = item?.RecordingPath ?? item?.ScreenPath;
            string? recording = item?.SourceEntry?.Recording;
            string? thumbnailView = item?.SourceEntry?.ThumbnailView;

            // The board's deep capture screens hold every capture's: one is told from another by its recording and view.
            string? replayed = item?.RecordingPath ?? (path is null ? null : $"{path}\u001F{RecordingScreen.KeyOf(recording, thumbnailView)}");

            // The same recording replayed already, or the same screen shown: it goes on as it is - the settings badges, shown again with
            // the image's words, hidden again.
            if (replayed is not null && string.Equals(replayed, this.thisReplayedPath, StringComparison.Ordinal) && this.InfoReplay.IsVisible)
            {
                this.UpdateInfoOverlay();
                return;
            }

            this.StopReplay();

            if (path is null)
            {
                return;
            }

            // ###########################################################################################
            // *** ITS RECORDING NOT ON THIS COMPUTER, ITS SCREEN IN THE BOARD'S DEEP CAPTURE SCREENS, LOCKED (owner request, 2026-12-08: "it
            // should not be possible to change T/DIV etc. in this case, as it does not have more data to show"; asked, "Locked virtual
            // scope"). *** Read off the UI thread; nothing of it sets the oscilloscope - nothing on it turns.
            // ###########################################################################################
            if (item?.RecordingPath is null)
            {
                RecordingScreens.Read? screen = await Task.Run(() =>
                {
                    RecordingScreens.Read? read = RecordingScreens.Find(path, recording, thumbnailView, out string why);

                    if (read is null)
                    {
                        Logger.Warning($"Could not read the screen of a deep capture [{recording}] in [{path}] - [{why}]");
                    }

                    return read;
                }, CancellationToken.None);

                if (ask != this.thisReplayAsk || screen is null)
                {
                    return;
                }

                this.thisReplayedPath = replayed;
                this.MainImageContainer.IsVisible = false;
                this.InfoReplay.IsVisible = true;
                this.InfoReplay.ShowStill(screen);
                this.UpdateInfoOverlay();
                return;
            }

            DeepTrace? trace;

            try
            {
                trace = await this.ReadReplayTraceAsync(path);
            }
            catch (Exception ex)
            {
                // Nothing may leave this: it runs as an image is shown. The picture stays.
                Logger.Warning($"Could not read the oscilloscope recording [{path}] - [{ex.Message}]");
                return;
            }

            // Another image shown meanwhile, or this window closed (LetGoOfReplay asks anew).
            if (ask != this.thisReplayAsk || trace is null)
            {
                return;
            }

            this.thisReplayedPath = replayed;
            this.MainImageContainer.IsVisible = false;
            this.InfoReplay.IsVisible = true;
            this.UpdateInfoOverlay();
            this.InfoReplay.Play(trace, item!.SourceEntry?.ThumbnailView);

            // The oscilloscope as the image's own sync sets it (ScheduleSelectedOscilloscopeImageSync) - the view it starts with.
            this.thisScopeSet = this.InfoReplay.View is { } view ? ScopeViewState.Of(view, trace.Channel) : null;
            this.thisScopeWanted = null;
        }

        // The image back in its place - the badges saying its settings with it (UpdateInfoOverlay) - and nothing more sent of the replay.
        private void StopReplay()
        {
            this.thisReplayedPath = null;
            this.thisScopeSet = null;
            this.thisScopeWanted = null;
            this.InfoReplay.Stop();

            if (this.InfoReplay.IsVisible)
            {
                this.InfoReplay.IsVisible = false;
                this.MainImageContainer.IsVisible = true;
                this.UpdateInfoOverlay();
            }
        }

        // ###########################################################################################
        // The recording at `path` read, off the UI thread and once while it is among the last few - null, and why logged, for one that
        // cannot be read.
        // ###########################################################################################
        private Task<DeepTrace?> ReadReplayTraceAsync(string path)
        {
            if (this.thisReplayTraces.TryGetValue(path, out Task<DeepTrace?>? read))
            {
                return read;
            }

            read = Task.Run(() =>
            {
                DeepTrace? trace = RecordingTrace.ReadFile(path, out string reason);

                if (trace is null)
                {
                    Logger.Warning($"Could not read the oscilloscope recording [{path}] - [{reason}]");
                }

                return trace;
            }, CancellationToken.None);

            this.thisReplayTraces[path] = read;
            this.thisReplayTraceOrder.Enqueue(path);

            while (this.thisReplayTraceOrder.Count > ReplayTracesKept)
            {
                this.thisReplayTraces.Remove(this.thisReplayTraceOrder.Dequeue());
            }

            return read;
        }

        // ###########################################################################################
        // THE REPLAY'S VIEW TURNED: the oscilloscope set to it - while "Synchronize oscilloscope" is checked and it has a session. Not
        // followed, the oscilloscope is taken to be where the replay is now, so that turning it on again sends only what is turned after.
        // ###########################################################################################
        private void SyncScopeToReplay()
        {
            if (this.InfoReplay.View is not { } view || this.InfoReplay.Trace is not { } trace)
            {
                return;
            }

            var now = ScopeViewState.Of(view, trace.Channel);

            if (!this.CanSendOscilloscopeCommands() || this.ReplayScope is null)
            {
                this.thisScopeSet = now;
                this.thisScopeWanted = null;
                return;
            }

            this.thisScopeWanted = now;

            if (this.thisScopeSyncing.IsCompleted)
            {
                this.thisScopeSyncing = this.SyncScopeAsync();
            }
        }

        // ###########################################################################################
        // What changed since the oscilloscope was last set, sent in turn - T/DIV, V/DIV and an edge's level first and waited for, then what
        // it triggers on and where 0 V stands (in volts, so after the V/DIV it is of). On the UI thread between its awaits.
        // ###########################################################################################
        private async Task SyncScopeAsync()
        {
            while (this.thisScopeWanted is { } wanted)
            {
                this.thisScopeWanted = null;

                ScopeViewState before = this.thisScopeSet ?? wanted;
                this.thisScopeSet = wanted;

                if (this.ReplayScope is not { } scope ||
                    (this.ThumbnailList.SelectedItem as ComponentImageItem)?.SourceEntry is not { } shown ||
                    ScopeViewChange.Between(before, wanted, advanced: scope.DeepCapture is not null) is not { } change)
                {
                    continue;
                }

                try
                {
                    if (change.SecondsPerDivision is not null || change.VoltsPerDivision is not null || change.EdgeTriggerLevel is not null)
                    {
                        // The image's own, with only what is to be set - each sent though it was the last sent: a knob may have been turned.
                        await scope.ApplyAsync(new ComponentImageEntry
                        {
                            BoardLabel = shown.BoardLabel,
                            Region = shown.Region,
                            Pin = shown.Pin,
                            Name = shown.Name,
                            File = shown.File,
                            Recording = shown.Recording,
                            TimeDiv = BaselineSettingWords.TimeDiv(change.SecondsPerDivision) ?? string.Empty,
                            VoltsDiv = BaselineSettingWords.VoltsDiv(change.VoltsPerDivision) ?? string.Empty,
                            TriggerLevelVolts = BaselineSettingWords.TriggerLevel(change.EdgeTriggerLevel) ?? string.Empty,
                        }, CancellationToken.None);
                    }

                    if (change.Trigger is { } trigger)
                    {
                        scope.SetTrigger(trigger.Edge, trigger.Pulse, trigger.Level);
                    }

                    if (change.ZeroVolts is double zero)
                    {
                        scope.SetZero(zero);
                    }
                }
                catch (Exception ex)
                {
                    // Nothing may leave this: the replay goes on, and the "Oscilloscope" tab's log says what the oscilloscope did.
                    Logger.Warning($"Could not set the oscilloscope as the replay in the component info window is set - [{ex.Message}]");
                }
            }
        }

        // The replay stops as this window goes, and nothing more is sent of it.
        private void LetGoOfReplay()
        {
            this.thisReplayAsk++;
            this.StopReplay();
        }

        // ###########################################################################################
        // What of the window's own input is the replay's: a press on it - its screen, its buttons, its line - never the image's (a left
        // press there went to the first image); the wheel on its SCREEN alone, which zooms it - on its buttons and line it goes to another
        // image, as everywhere else in the panel (owner request, 2026-12-08: "make the mousewheel scroll thumbnails, whenever the mouse
        // cursor is not hovering the exact image or deep scan"); and Up, Down and numpad + and - (VirtualScopeKeys) while it is shown.
        // ###########################################################################################
        private bool IsOnReplay(object? source) =>
            this.InfoReplay.IsVisible && source is Visual visual && (ReferenceEquals(visual, this.InfoReplay) || this.InfoReplay.IsVisualAncestorOf(visual));

        // A screen shown locked zooms nothing: the wheel goes to another image there too.
        private bool IsPointerOnReplayScreen(PointerEventArgs e)
        {
            if (!this.InfoReplay.IsVisible || this.InfoReplay.IsStill)
            {
                return false;
            }

            Control screen = this.InfoReplay.Screen;
            Point at = e.GetPosition(screen);
            return at.X >= 0 && at.Y >= 0 && at.X <= screen.Bounds.Width && at.Y <= screen.Bounds.Height;
        }

        private bool TakeReplayKey(KeyEventArgs e) =>
            this.InfoReplay.IsVisible &&
            e.KeyModifiers == KeyModifiers.None &&
            e.Key is Key.Up or Key.Down or Key.Add or Key.Subtract &&
            this.InfoReplay.TakeKey(e.Key);
    }
}
