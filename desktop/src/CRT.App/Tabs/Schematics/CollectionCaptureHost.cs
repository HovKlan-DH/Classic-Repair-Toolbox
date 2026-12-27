using Avalonia;
using Avalonia.Controls;
using Handlers.Collections;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "CAPTURE INTO COLLECTION" IN THE VIRTUAL OSCILLOSCOPE (owner request, 2026-12-06: "Clicking "Capture into collection" should call
    // the "virtual oscilloscope"", "if it is called via the "Capture into collection", then it should not show the current and active
    // baseline at the right-side, as this is not relevant here"; asked, "Only the image shown"). What BaselineCaptureWindow captures for
    // when the component info window asks (ComponentInfoWindow.CaptureButtons.cs):
    //
    //   - ONE PIN: the image shown's - none for a picture of the component, its pin typed in the collection's window - captured as often
    //     as wanted, each capture ADDED to the collection picked for the board as it is taken, with what that window showed of its
    //     component and its drawn pinout as the virtual oscilloscope opened (ShownForCollection), and the oscilloscope it was taken with.
    //   - AN IMAGE CAPTURE goes in as the screen's picture with the settings read back; A DEEP CAPTURE as the picture drawn from its
    //     recording, and the recording (CollectionStore.AddCapture) - replayed on the screen, "Set view as thumbnail" drawing its picture
    //     by the view shown (CollectionStore.ReplacePicture), as the collection's own replay window does.
    //   - Its one row is its latest capture, its files where the collection keeps them - what the screen shows once captured.
    //   - NOTHING GOES INTO A DRAFT OR ANYWHERE ELSE: the image folder and "Attach image to worklog" went from the component info window
    //     with its own capturing (owner decision, asked: "Drop them") - a collection reaches a worklog by "Attach collection to worklog".
    // ###########################################################################################
    internal sealed class CollectionCaptureHost : IBaselineCaptureHost
    {
        private readonly CollectionContext thisContext;
        private readonly string thisLocalId;
        private readonly ComponentImageEntry thisShown;
        private readonly ShownForCollection thisWindowShowed;
        private readonly List<ComponentPaneBaselineRow> thisRows = [];

        // The collection's name as last read - its window may rename it meanwhile.
        private string thisName;

        // The latest capture's picture in the collection, by its checksum - what "Set view as thumbnail" draws anew.
        private string? thisLatestSha256;

        internal CollectionCaptureHost(
            CollectionContext context,
            LocalCollection collection,
            ComponentImageEntry shown,
            string title,
            ShownForCollection windowShowed,
            Window? owner)
        {
            ArgumentNullException.ThrowIfNull(context);
            ArgumentNullException.ThrowIfNull(collection);
            ArgumentNullException.ThrowIfNull(shown);
            ArgumentNullException.ThrowIfNull(windowShowed);

            this.thisContext = context;
            this.thisLocalId = collection.LocalId;
            this.thisName = CollectionSharing.NameOf(collection);
            this.thisShown = shown;
            this.thisWindowShowed = windowShowed;
            this.ShownTitle = title;
            this.OwnerWindow = owner;
        }

        // The collection its captures go into, and the image shown they are of.
        internal string LocalId => this.thisLocalId;

        internal ComponentImageEntry Shown => this.thisShown;

        // Called with where a capture waits, as it is written - for a test.
        internal Action<string>? CaptureWrittenForTests { get; set; }

        public IBaselineScope? Scope => this.thisContext.Scope?.Invoke();

        public string? CollectionName => this.thisName;

        public string ShownLabel => this.thisShown.BoardLabel.Trim();

        public string ShownTitle { get; }

        public string ShownRegion => this.thisShown.Region?.Trim() ?? string.Empty;

        public bool BoardHasRegions => this.thisContext.Region is not null;

        public IReadOnlyList<ComponentPaneBaselineRow> BaselineRows => this.thisRows;

        public IEnumerable<string> ExpectedReadingChoices => [];

        // No round of pins to go round - nothing waits for Enter, and no pin is said.
        public bool EnterToCapture { get => false; set { } }

        public bool SaysPins { get => false; set { } }

        // "Capture as", remembered for every collection's capturing.
        public bool CaptureDeep { get => UserSettings.CollectionDeepCapture; set => UserSettings.SetCollectionDeepCapture(value); }

        public Func<WindowPlace?>? RunWindowPlace => this.thisContext.ScopeWindowPlace;

        public Action<WindowPlace>? RememberRunWindowPlace => this.thisContext.RememberScopeWindowPlace;

        public Window? OwnerWindow { get; }

        public (PixelRect WorkingArea, double Scaling)? CaptureWindowScreenForTests { get; set; }

        // ###########################################################################################
        // The pin of the image shown - a baseline's, with its signal name - or none for a picture of the component (CollectionCaptures).
        // ###########################################################################################
        public IReadOnlyList<BaselineRunPin> RunPins()
        {
            bool baseline = ComponentImageKinds.IsScopeBaseline(this.thisShown);
            string pin = this.thisShown.Pin?.Trim() ?? string.Empty;
            string name = baseline ? this.thisShown.Name?.Trim() ?? string.Empty : string.Empty;

            return [new BaselineRunPin(pin, ComponentVocabulary.PinNumberOf(pin), name, string.Empty, 0)];
        }

        // The page is never shown - no case to draw.
        public void ShowCaseOn(PinoutDrawing drawing)
        {
        }

        // Its rows name their files where the collection keeps them.
        public string? ResolvePictureOf(ComponentImageEntry entry) =>
            RecordingPicture.PathOf(entry, path => File.Exists(path) ? path : null);

        // No fields to change.
        public void CommitBaselineEdits()
        {
        }

        public Task<BaselineScopeCapture?> TakeCaptureAsync(StyledElement anchor, Action<string?> sayProblem) =>
            this.Scope is { } scope
                ? ScopeCaptureFiles.TakeAsync(scope, anchor, sayProblem, this.CaptureWrittenForTests)
                : Task.FromResult<BaselineScopeCapture?>(null);

        public Task<BaselineScopeCapture?> KeepDeepCaptureAsync(DeepTrace trace, string? direction, Action<string?> sayProblem) =>
            ScopeCaptureFiles.KeepDeepAsync(trace, direction, sayProblem, this.CaptureWrittenForTests);

        // ###########################################################################################
        // `capture` ADDED to the collection, under `anchor`'s "please wait": its picture - a deep capture's drawn from its recording, which
        // goes in beside it - the pin and signal of the image shown, the settings it was taken with, and what the component info window
        // showed of its component. The capture kept for the moment goes once it is in; why it is not, said. The picture's file, or null.
        // ###########################################################################################
        public async Task<string?> PutCaptureAsync(
            StyledElement anchor,
            BaselineScopeCapture capture,
            ComponentPaneBaselineRow? row,
            string pin,
            string signal,
            string machineState,
            Action<string?> sayProblem)
        {
            ArgumentNullException.ThrowIfNull(anchor);
            ArgumentNullException.ThrowIfNull(capture);
            ArgumentNullException.ThrowIfNull(sayProblem);

            CollectionStore store = this.thisContext.Store;
            LocalCapture local = CollectionCaptures.CaptureOf(
                this.thisShown, capture.Settings, this.thisWindowShowed.Component, this.thisContext.OscilloscopeName?.Invoke(), DateTimeOffset.UtcNow);
            CaptureAdded added;

            try
            {
                added = await BusyOverlay.RunLocalAsync(anchor, CrtWaitWording.AddingToCollection, () => Task.Run(() =>
                {
                    byte[]? recording = capture.Trace is null ? null : File.ReadAllBytes(capture.Path);
                    byte[] png = capture.Trace is { } trace ? RecordingPicture.PngOf(trace, null) : File.ReadAllBytes(capture.Path);

                    return store.AddCapture(this.thisLocalId, png, local, this.thisWindowShowed.Pinout, recording);
                }));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Logger.Warning($"Could not add a capture to the oscilloscope collection [{this.thisName}]: {ex.Message}");
                sayProblem(CollectionCaptureHost.NotAdded(this.thisName));
                return null;
            }

            this.thisName = added.Collection is { } collection ? CollectionSharing.NameOf(collection) : this.thisName;

            switch (added.Kind)
            {
                case CaptureAddedKind.Added:
                    break;

                case CaptureAddedKind.AlreadyIn:
                    sayProblem($"The very same screen is in [{this.thisName}] already - nothing was added.");
                    return null;

                case CaptureAddedKind.Refused:
                    sayProblem($"Not added to [{this.thisName}]: {added.Problem}");
                    return null;

                default:
                    sayProblem(added.Collection is null ? CollectionCaptureHost.Gone(this.thisName) : CollectionCaptureHost.NotAdded(this.thisName));
                    return null;
            }

            LocalCapture kept = added.Collection!.Captures[^1];

            this.thisLatestSha256 = kept.Sha256;
            this.thisRows.Clear();
            this.thisRows.Add(ComponentPaneBaselineRow.From(this.RowOf(kept)));
            ScopeCaptureFiles.Delete(capture.Path);

            // Its window, if open, lists it - and every component info window's drop-down counts it.
            this.thisContext.CollectionChanged?.Invoke(this.thisLocalId);
            return this.thisRows[0].Committed.File;
        }

        internal static string NotAdded(string collection) => $"Could not add it to [{collection}] - see \"Errors and warnings\" on the \"Configuration\" tab.";

        internal static string Gone(string collection) => $"The collection [{collection}] is no longer on this computer - nothing was added.";

        // A capture as the screen and the fields show it: its files where the collection keeps them, its pin and settings.
        private ComponentImageEntry RowOf(LocalCapture capture) => new()
        {
            BoardLabel = this.thisShown.BoardLabel,
            Region = this.thisShown.Region,
            Pin = capture.Pin ?? string.Empty,
            Name = capture.SignalName ?? string.Empty,
            ExpectedOscilloscopeReading = capture.ExpectedReading ?? string.Empty,
            File = this.thisContext.Store.CapturePath(this.thisLocalId, capture.Sha256),
            Recording = capture.RecordingSha256 is { } recording ? this.thisContext.Store.RecordingPath(this.thisLocalId, recording) : string.Empty,
            ThumbnailView = capture.RecordingView ?? string.Empty,
            TimeDiv = capture.TimePerDivision ?? string.Empty,
            VoltsDiv = capture.VoltsPerDivision ?? string.Empty,
            TriggerLevelVolts = capture.TriggerLevel ?? string.Empty,
        };

        // ###########################################################################################
        // "SET VIEW AS THUMBNAIL" on the latest capture replayed: its picture drawn anew by `view`, its settings that view's - as the
        // collection's own replay window sets it (CollectionWindow.SetThumbnailViewAsync), and not while the collection is being shared.
        // ###########################################################################################
        public void SetThumbnailView(ComponentPaneBaselineRow row, string view, ScopeSettingsReading settings, DeepTrace? trace, Action<string?> sayProblem)
        {
            ArgumentNullException.ThrowIfNull(sayProblem);

            if (trace is null || this.thisLatestSha256 is not { } sha256 || !this.thisRows.Contains(row))
            {
                return;
            }

            if (this.thisContext.IsBeingShared?.Invoke(this.thisLocalId) == true)
            {
                sayProblem(CollectionWindow.WaitForTheShareToSetView);
                return;
            }

            this.SetViewWork = this.SetViewAsync(row, sha256, view, settings, trace, sayProblem);
        }

        // The picture being drawn anew - for a test.
        internal Task SetViewWork { get; private set; } = Task.CompletedTask;

        private async Task SetViewAsync(
            ComponentPaneBaselineRow row, string sha256, string view, ScopeSettingsReading settings, DeepTrace trace, Action<string?> sayProblem)
        {
            LocalCollection? changed;

            try
            {
                changed = await Task.Run(() => this.thisContext.Store.ReplacePicture(
                    this.thisLocalId, sha256, RecordingPicture.PngOf(trace, view), capture => CollectionCaptures.WithView(capture, view, settings)));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
            {
                Logger.Warning($"Could not draw a capture of [{this.thisName}] by another view: {ex.Message}");
                changed = null;
            }

            if (changed?.Captures.FirstOrDefault(capture => capture.RecordingSha256 is not null && capture.RecordingSha256 == ShaOfRecording(row)) is not { } kept)
            {
                sayProblem(CollectionWindow.ThumbnailNotSet);
                return;
            }

            // The row as the collection now keeps it - a later capture may have taken its place meanwhile.
            if (this.thisRows.Contains(row))
            {
                this.thisLatestSha256 = kept.Sha256;
                ComponentImageEntry now = this.RowOf(kept);

                row.Committed = now;
                row.File = now.File;
                row.ThumbnailView = now.ThumbnailView;
                row.TimeDiv = now.TimeDiv;
                row.VoltsDiv = now.VoltsDiv;
                row.TriggerLevel = now.TriggerLevelVolts;
                this.RowChanged?.Invoke();
            }

            this.thisContext.CollectionChanged?.Invoke(this.thisLocalId);
        }

        // Its row changed by itself - drawn by another view - for the window to show it.
        internal event Action? RowChanged;

        // The checksum the recording of `row` is kept under - its file's name.
        private static string ShaOfRecording(ComponentPaneBaselineRow row) => Path.GetFileNameWithoutExtension(row.Committed.Recording ?? string.Empty);
    }
}
