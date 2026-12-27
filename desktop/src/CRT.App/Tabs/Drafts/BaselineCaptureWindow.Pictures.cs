using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media.Imaging;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;
using Handlers.Theming;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's PICTURES AND BUTTONS (see BaselineCaptureWindow.axaml.cs for the file map): the pin shown's ONE picture as
    // tall as the window allows - its baseline as the draft has it - read off the UI thread, replaying as it is pointed at where it is a
    // recording; a recording's replayed in the virtual oscilloscope as it is clicked, any other picture large, the hint following the
    // pointer saying which. And what can be pressed now, in both windows.
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        // ---- the pictures -----------------------------------------------------------------------

        // Big pictures of the baselines, by their file - read once while the window is open - and the reads under way.
        private readonly Dictionary<string, Bitmap?> thisImages = new(StringComparer.Ordinal);
        private readonly Queue<string> thisImageOrder = new();
        private readonly Dictionary<string, Task> thisImagesBeingRead = new(StringComparer.Ordinal);
        private const int ImagesKept = 24;

        // ###########################################################################################
        // THE PIN SHOWN'S ONE PICTURE, as tall as the window allows (owner request, 2026-12-05: "I only want to see the thumbnail or
        // baseline"): its baseline as the draft has it, green once captured in this window, the strip over it saying WHAT IT IS - a
        // "Baseline image", a picture of the oscilloscope's screen, or a "Baseline capture", a deep capture's recording (owner request,
        // 2026-12-06: "it needs to be clear if the image is a "Baseline image" or a "Baseline capture", so put this in the header instead of
        // only "Baseline""). The virtual oscilloscope's screen follows (ShowScreen).
        // ###########################################################################################
        private void ShowPictures(BaselineCaptureTarget target)
        {
            ComponentPaneBaselineRow? row = target.Row;
            ComponentImageEntry? baseline = target.HasBaselinePicture ? row!.Committed : null;

            this.SingleFrame.IsVisible = true;
            this.SingleHeader.IsVisible = baseline is not null;
            this.NoImageText.IsVisible = baseline is null;
            this.NoImageText.Text = ComponentPaneWording.RunNoPicture(row is not null);

            if (baseline is not null)
            {
                BoldRuns.ShowMarked(this.SingleHeaderText, ComponentPaneWording.RunPictureHeader(
                    ComponentPaneWording.PictureKind(BaselineCaptureWindow.RecordingOf(baseline).Length > 0), ComponentPaneWording.RunSettings(baseline)));
            }

            BaselineCaptureWindow.ShowCaptureState(this.SingleFrame, this.SingleHeader, target.Step.IsCaptured);
            this.ShowImage(this.CurrentImage, baseline is null ? null : row);
            this.ShowScreen(target);
        }

        // No pin shown: no screen of one.
        private void ShowNoScreen()
        {
            this.thisScreen = CaptureScreen.None;
            this.thisReplay?.Stop();

            if (this.thisRunWindow is { } window)
            {
                window.ScreenView.IsVisible = false;
                window.PictureImage.IsVisible = false;
                window.NoScreenText.IsVisible = false;
            }
        }

        // Whether `target`'s picture here is replayed in the virtual oscilloscope as it is clicked: its deep capture set here, or a baseline
        // whose recording is on this computer. A capture waiting is not this picture - the draft's baseline is (OpenShownPicture).
        private bool IsReplayedInScope(BaselineCaptureTarget target) =>
            (target.Step.IsCaptured && !target.IsWaiting && target.Trace is not null) ||
            (target.HasBaselinePicture && this.IsRecordingHere(target.Row!.Committed));

        // A picture's frame and strip: green once set as the pin's baseline in this window - any other quiet.
        private static void ShowCaptureState(Border frame, Border header, bool setHere)
        {
            frame.Classes.Set("Captured", setHere);
            header.Classes.Set("Captured", setHere);
        }

        // The pins picked, and those captured here - set as baselines, or waiting to be - framed on the case.
        private void ShowCase()
        {
            static List<int> Numbers(IEnumerable<BaselineRunStep> steps) =>
                steps.Where(step => step.Pin.Number is not null).Select(step => step.Pin.Number!.Value).Distinct().ToList();

            this.CasePinout.ShowChosen(
                Numbers(this.Steps().Where(step => step.IsPicked)),
                Numbers(this.thisTargets.Where(target => target.IsCapturedHere).Select(target => target.Step)));
            this.CasePinout.MarkPin(this.CurrentForTests?.Step.Pin.Number);
        }

        private bool IsNextTarget(BaselineCaptureTarget target) =>
            this.NextInRound() is int next and >= 0 && ReferenceEquals(this.thisTargets[next], target);

        // While a round goes, the pin it goes on to - over the pin shown, and marked in the list; nothing to name otherwise.
        private void ShowNext()
        {
            int next = this.NextInRound();

            this.NextBorder.IsVisible = this.thisRun is not null;

            BoldRuns.SetMarkedText(this.NextText, next >= 0
                ? ComponentPaneWording.RunNext(this.thisTargets[next].Step)
                : this.CurrentForTests is { } shown && this.thisRun?.Left.Contains(shown) == true
                    ? ComponentPaneWording.RunShownIsLast
                    : ComponentPaneWording.RunNext(null));

            foreach (BaselineCaptureTarget target in this.thisTargets)
            {
                target.ShowState(next >= 0 && ReferenceEquals(this.thisTargets[next], target));
            }
        }

        // How far it is: of a round going, its pins captured; else how many of the checked baselines are captured in this window - set,
        // or waiting to be.
        private void ShowProgress()
        {
            if (this.thisRun is { } run)
            {
                BoldRuns.SetMarkedText(this.ProgressText, ComponentPaneWording.RunRoundProgress(run.Targets.Count, run.Targets.Count - run.Left.Count));
                return;
            }

            List<BaselineCaptureTarget> picked = this.thisTargets.Where(target => target.Step.IsPicked).ToList();
            BoldRuns.SetMarkedText(this.ProgressText, ComponentPaneWording.RunProgress(picked.Count, picked.Count(target => target.IsCapturedHere)));
        }

        // ###########################################################################################
        // What can be pressed now, in both windows: the button that captures the pins - "Capture baseline for pin [4]" or "for [12] pins"
        // as it will capture them (owner request, 2026-12-06), greyed out with no pin checked or selected, "Stop capturing" while it goes
        // round them; in the virtual oscilloscope "Capture as" - "Deep capture" only where it is offered, "Image capture" picked then -
        // its capture, the pin before and after (none for a collection's one pin), and the keys of the way of capturing chosen.
        // ###########################################################################################
        private void ShowButtons()
        {
            bool any = this.thisTargets.Count > 0;
            bool morePins = this.thisTargets.Count > 1 || !this.IsForCollection;
            IReadOnlyList<string> pins = this.RoundPins();

            this.NoDeepCaptureText.Text = ComponentPaneWording.RunNoDeepCapture;
            this.NoDeepCaptureText.IsVisible = this.thisConnected && !this.IsDeepOffered;
            this.EnterToCaptureCheckBox.IsEnabled = this.IsLiveOffered;
            BoldRuns.SetMarkedText(this.RunButtonText, this.thisRun is null ? ComponentPaneWording.CaptureBaselineFor(pins) : ComponentPaneWording.StopCapturing);
            this.RunButton.IsEnabled = this.thisRun is not null || (this.thisConnected && pins.Count > 0);

            if (this.thisRunWindow is { } window)
            {
                window.DeepModeButton.IsEnabled = this.IsDeepOffered;
                window.DeepModeButton.Classes.Set("Selected", this.IsDeepWanted);
                window.ImageModeButton.Classes.Set("Selected", !this.IsDeepWanted);
                ToolTip.SetTip(window.DeepModeButton, this.IsDeepOffered || !this.thisConnected ? ComponentPaneWording.DeepCaptureTip : ComponentPaneWording.DeepCaptureNotOffered);
                window.CaptureButton.IsEnabled = this.thisConnected && this.CurrentForTests is not null;
                ToolTip.SetTip(window.CaptureButton, this.IsForCollection ? ComponentPaneWording.CaptureIntoCollectionTip : ComponentPaneWording.CaptureIntoDraftTip);
                window.PreviousButton.IsVisible = morePins;
                window.NextButton.IsVisible = morePins;
                window.PreviousButton.IsEnabled = any;
                window.NextButton.IsEnabled = any;
                window.RunButton.Content = ComponentPaneWording.StopCapturing;
                window.RunButton.IsVisible = this.thisRun is not null;
                window.IdleText.Text = this.IsForCollection ? VirtualScopeWording.CollectionIdle : VirtualScopeWording.RunIdle;
                window.ShowKeys(imageCapture: !this.IsDeepWanted, pins: morePins);
            }
        }

        // A new baseline's signal name as typed - kept with its line.
        private void CommitName()
        {
            if (this.CurrentForTests is { } target && this.NamePanel.IsVisible)
            {
                target.Step.Name = this.NameBox.Text?.Trim() ?? string.Empty;
                target.ShowLabel();
            }
        }

        // ###########################################################################################
        // A baseline's picture, large - read, or its recording drawn, off the UI thread from where the draft keeps it, at most once
        // while the window is open; its thumbnail stands in until then. Never disposed by hand: one still drawn would take the render thread down.
        // ###########################################################################################
        private void ShowImage(Image image, ComponentPaneBaselineRow? row)
        {
            string file = row is null ? string.Empty : BaselineCaptureWindow.PictureKeyOf(row.Committed);

            image.Tag = file;

            if (row is null || file.Length == 0)
            {
                image.Source = null;
                return;
            }

            if (this.thisImages.TryGetValue(file, out Bitmap? kept))
            {
                image.Source = kept ?? row.Thumbnail;
                return;
            }

            image.Source = row.Thumbnail;

            // One read per file at a time: two images may show the same one.
            if (!this.thisImagesBeingRead.TryGetValue(file, out Task? reading) || reading.IsCompleted)
            {
                ComponentImageEntry baseline = row.Committed;
                this.thisImagesBeingRead[file] = this.ReadImageAsync(file, () => this.thisHost?.ResolvePictureOf(baseline), baseline.ThumbnailView, baseline.Recording);
            }
        }

        // ###########################################################################################
        // An image capture waiting to be set as a baseline, large - read off the UI thread from where it waits (`path`), once while the
        // window is open.
        // ###########################################################################################
        private void ShowCaptureImage(Image image, string path)
        {
            string file = "waiting|" + path;

            image.Tag = file;

            if (this.thisImages.TryGetValue(file, out Bitmap? kept))
            {
                image.Source = kept;
                return;
            }

            image.Source = null;

            if (!this.thisImagesBeingRead.TryGetValue(file, out Task? reading) || reading.IsCompleted)
            {
                this.thisImagesBeingRead[file] = this.ReadImageAsync(file, () => path, null, null);
            }
        }

        // A baseline's picture by its files and the view it is drawn by - "" for one with neither file.
        private static string PictureKeyOf(ComponentImageEntry baseline) =>
            ComponentImageKinds.ImageSourceOf(baseline).Trim().Length == 0
                ? string.Empty
                : $"{baseline.File?.Trim()}|{baseline.Recording?.Trim()}|{baseline.ThumbnailView?.Trim()}|{baseline.RecordingScreen?.Trim()}";

        // A big picture read from where `pathOf` says it lies - a recording drawn by `thumbnailView` - kept as `file`, and shown wherever
        // it is still wanted.
        private async Task ReadImageAsync(string file, Func<string?> pathOf, string? thumbnailView, string? recording)
        {
            try
            {
                string? path = pathOf();
                Bitmap? bitmap = await Task.Run(() => BaselineCaptureWindow.Decode(path, thumbnailView, recording), CancellationToken.None);

                if (!this.thisImages.ContainsKey(file))
                {
                    this.thisImages[file] = bitmap;
                    this.thisImageOrder.Enqueue(file);

                    while (this.thisImageOrder.Count > ImagesKept)
                    {
                        this.thisImages.Remove(this.thisImageOrder.Dequeue());
                    }
                }

                if (bitmap is not null)
                {
                    foreach (Image image in new[] { this.CurrentImage, this.NowImage, this.OldImage }.Where(image => string.Equals(image.Tag as string, file, StringComparison.Ordinal)))
                    {
                        image.Source = bitmap;
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not show the oscilloscope baseline [{file}] - [{ex.Message}]");
            }
        }

        // How wide a baseline's recording is drawn large.
        private const int RecordingDrawnWidth = 1400;

        private static Bitmap? Decode(string? path, string? thumbnailView, string? recording)
        {
            if (RecordingPicture.IsDrawn(path))
            {
                return RecordingPicture.OfFile(path!, RecordingDrawnWidth, thumbnailView, recording);
            }

            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path) || !ContributionPackaging.IsDisplayableImageFile(path))
            {
                return null;
            }

            try
            {
                // Read so that the draft's file can still be replaced or deleted meanwhile - by a capture of it, say.
                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);

                // An oscilloscope's screen is small; a photo given as a baseline is read no wider than the window can show it.
                return stream.Length > 4_000_000 ? Bitmap.DecodeToWidth(stream, 1600, BitmapInterpolationMode.MediumQuality) : new Bitmap(stream);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not read the picture [{path}] - [{ex.Message}]");
                return null;
            }
        }

        // ---- every picture, large ---------------------------------------------------------------

        // ###########################################################################################
        // THE PIN'S PICTURE CLICKED HERE (owner request, 2026-12-05: "When I then click the thumbnail image, and it is a deep capture, then it
        // should go to the "virtual oscilloscope" window, where I can tweak the baseline"): a deep capture taken here replayed there - in a
        // round, which waits for it - a baseline whose recording is here replayed there; any other large.
        // ###########################################################################################
        internal void OpenShownPicture()
        {
            if (this.IsBusy || this.CurrentForTests is not { } target)
            {
                return;
            }

            this.HidePictureHints();

            // *** A CAPTURE WAITING IS THE SCREEN'S, NOT THIS PICTURE'S (code review, 2026-12-11). *** This picture is the baseline the
            // draft has until the capture is set (owner request, 2026-12-10: "Until this is clicked then I want to see the old baseline
            // image as-is") - clicked, the capture opened in its place. That baseline it is: replayed on the screen where it is a recording,
            // else seen large.
            if (target.IsWaiting)
            {
                if (target.HasBaselinePicture)
                {
                    this.thisPictureReads.Add(this.ReplayBaselineOnScreenAsync(target));
                }

                return;
            }

            // A deep capture set here, on the screen.
            if (target.Step.IsCaptured && target.Trace is not null)
            {
                this.thisShowLive = false;
                this.thisBaselineOnScreen = null;
                this.thisShowCapture = this.thisRun is not null;
                this.OpenRunWindow();
                this.ShowCurrent();
                this.OnRunPinShown();
                return;
            }

            if (this.IsReplayedInScope(target))
            {
                this.thisPictureReads.Add(this.ReplayBaselineOnScreenAsync(target));
                return;
            }

            this.OpenPicture(target);
        }

        private void OnShownPicturePressed(object? sender, PointerPressedEventArgs e)
        {
            if (BaselineCaptureWindow.IsLeftPress(sender, e))
            {
                this.OpenShownPicture();
            }
        }

        // The current and active baseline beside the virtual oscilloscope's screen: replayed on the screen where it can be, else large.
        private void OnOldPicturePressed(object? sender, PointerPressedEventArgs e)
        {
            if (BaselineCaptureWindow.IsLeftPress(sender, e) && this.CurrentForTests is { } active)
            {
                this.HidePictureHints();
                this.thisPictureReads.Add(this.ReplayBaselineOnScreenAsync(active));
            }
        }

        private static bool IsLeftPress(object? sender, PointerPressedEventArgs e)
        {
            if (sender is not Visual visual || !e.GetCurrentPoint(visual).Properties.IsLeftButtonPressed)
            {
                return false;
            }

            e.Handled = true;
            return true;
        }

        // ###########################################################################################
        // What a click on a picture does, beside the pointer while it is over one there is (owner request, 2026-11-20: "have the
        // hover/helper text follow the mouse") - drawn in the window it is in and taking no click, never a tooltip (PointerHintGeometry):
        // the pin's picture here, the current and active baseline in the virtual oscilloscope.
        // ###########################################################################################
        private void OnPicturePointerMoved(object? sender, PointerEventArgs e)
        {
            bool inScope = sender is Visual visual && this.thisRunWindow is { } run && ReferenceEquals(TopLevel.GetTopLevel(visual), run);
            (Canvas layer, Border hint, TextBlock text) = inScope
                ? (this.thisRunWindow!.HintLayer, this.thisRunWindow.PictureHint, this.thisRunWindow.PictureHintText)
                : (this.HintLayer, this.PictureHint, this.PictureHintText);

            if (sender is not Panel picture || !picture.Children.OfType<Image>().Any(image => image.Source is not null && image.IsVisible))
            {
                hint.IsVisible = false;
                return;
            }

            // A recording is replayed in the virtual oscilloscope - there, on its screen.
            text.Text = inScope
                ? this.thisBaselineReplayable ? ComponentPaneWording.PictureHintReplay : ComponentPaneWording.PictureHint
                : this.CurrentForTests is { } shown && this.IsReplayedInScope(shown) ? ComponentPaneWording.PictureHintVirtualScope : ComponentPaneWording.PictureHint;
            hint.IsVisible = true;
            hint.Measure(Size.Infinity);

            Point place = PointerHintGeometry.Place(e.GetPosition(layer), hint.DesiredSize, layer.Bounds.Size);

            Canvas.SetLeft(hint, place.X);
            Canvas.SetTop(hint, place.Y);
        }

        private void OnPicturePointerExited(object? sender, PointerEventArgs e) => this.HidePictureHints();

        private void HidePictureHints()
        {
            this.PictureHint.IsVisible = false;

            if (this.thisRunWindow is { } window)
            {
                window.PictureHint.IsVisible = false;
            }
        }

        // ###########################################################################################
        // `target`'s baseline large, as it now is; nothing for one with no picture. `baselineOnly`: the current and active baseline beside
        // the virtual oscilloscope's screen, over that window.
        // ###########################################################################################
        internal void OpenPicture(BaselineCaptureTarget target, bool baselineOnly = false)
        {
            ArgumentNullException.ThrowIfNull(target);

            // Over the window it was asked from - the virtual oscilloscope's current and active baseline over that one; this page never
            // shown (the virtual oscilloscope alone, its recording not read yet), over the window that was opened over.
            Window over = baselineOnly && this.thisRunWindow is { } runWindow ? runWindow
                : this.IsVisible ? this
                : this.thisAloneOver ?? this.thisHost?.OwnerWindow ?? this;
            ComponentPaneBaselineRow? row = target.Row;

            if (row is null || BaselineCaptureWindow.PictureKeyOf(row.Committed).Length == 0)
            {
                return;
            }

            string title = ComponentPaneWording.RunPictureTitle(
                target.Step,
                baselineOnly ? ComponentPaneWording.PictureActive : ComponentPaneWording.PictureKind(BaselineCaptureWindow.RecordingOf(row.Committed).Length > 0));
            string? path = this.thisHost?.ResolvePictureOf(row.Committed);
            string named = ComponentPaneWording.RunSettingsNamed(row.Committed);

            if (RecordingPicture.IsDrawn(path))
            {
                this.thisPictureReads.Add(this.OpenRecordingPictureAsync(title, named, path!, row.Committed.ThumbnailView, row.Committed.Recording, over));
                return;
            }

            var shown = new WorklogPhotoViewerWindow();
            shown.Initialize(title, named, path);
            this.ShowPicture(shown, over);
        }

        // ###########################################################################################
        // *** A RECORDING SEEN LARGE IS DRAWN OFF THE UI THREAD (code review, 2026-12-07). *** Its 1.4 million points were drawn 1400 wide
        // inside the click, the window frozen meanwhile. The viewer opens once the picture is drawn - a picture of its own, never one the
        // window keeps - and not at all once the window has closed.
        // ###########################################################################################
        private async Task OpenRecordingPictureAsync(string title, string named, string path, string? thumbnailView, string? recording, Window over)
        {
            try
            {
                Bitmap? drawn = await Task.Run(() => RecordingPicture.OfFile(path, RecordingDrawnWidth, thumbnailView, recording), CancellationToken.None);

                if (this.thisClosed)
                {
                    drawn?.Dispose();
                    return;
                }

                var shown = new WorklogPhotoViewerWindow();

                if (drawn is not null)
                {
                    shown.Initialize(title, named, drawn);
                }
                else
                {
                    shown.Initialize(title, named, path);
                }

                this.ShowPicture(shown, over);
            }
            catch (Exception ex)
            {
                Logger.Warning($"Could not show the oscilloscope recording [{path}] large - [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // A picture large, over `over` - and gone at a click anywhere outside it, as Escape and its "Close" do (owner request,
        // 2026-11-20: "when I click with mouse outside it, then it should also close the window"): shown beside that window, never
        // as a dialog, which would refuse that click.
        // ###########################################################################################
        private void ShowPicture(WorklogPhotoViewerWindow viewer, Window over)
        {
            this.HidePictureHints();
            viewer.ClosesWhenLeft = true;

            if (this.ShowPictureOverrideForTests is { } show)
            {
                show(viewer);
                return;
            }

            viewer.Show(over);
        }
    }
}
