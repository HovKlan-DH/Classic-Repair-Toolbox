using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // THE COMPONENT'S BASELINES WITH THE OSCILLOSCOPE (owner requests, 2026-11-18: "how I easily can take an entire oscilloscope
    // baseline in one go - e.g. for updating it", and 2026-11-20: "Remove the button named "Capture from my oscilloscope" ... Rename
    // "Capture pin by pin" to "Capture from oscilloscope pin-by-pin" ... open this in a new window"). See ComponentPane.axaml.cs for
    // the file map.
    //
    //   - "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" opens BaselineCaptureWindow on the component shown - ONE window, brought to the
    //     front when it is open already - and the pane closes it as another component or region is shown, or as it lets go; it
    //     tells it when the oscilloscope comes or goes (ShowCaptureOffer) and when the baselines are read again (FollowRows).
    //   - EVERY CAPTURE IS THE PANE'S, IN TWO HALVES: TakeCaptureAsync - the screen and what the oscilloscope says it is set to, the
    //     screen kept in the user's OWN app data folder (AppConfig.ScopeCaptureWaitFolder, never the shared temporary one) for the
    //     moment until it is in the draft - and PutCaptureAsync, as "Set view as baseline" sets it (owner request, 2026-12-10: "do not set
    //     a new baseline image until the user click this "Set as baseline""; BaselineCaptureWindow.Waiting.cs): into the baseline - or a
    //     new one - as ONE step of the draft, saved, the screen kept meanwhile gone. Under the "please wait" of the window that asked
    //     (`anchor`). The settings read back are what the baseline stores (BaselineSettingWords), a value not answered leaving its own as
    //     it was.
    //   - THE WINDOW'S FIELDS ARE THE PANE'S BASELINE ROWS (owner request, 2026-12-06: "I need to be able to overwrite all values
    //     manually"): bound to the very row the pane holds, and into the draft as a box there is left (CommitBaselineEdits).
    //   - "CAPTURE AGAIN" on a baseline opens the window on its pin and captures there (owner request, 2026-11-20: "better than just do
    //     an instant-capture, without having good possibility to review") - waiting there to be set as the baseline, its fields to be
    //     changed there.
    //   - THE COMPONENT INFO WINDOW'S "CAPTURE NEW BASELINE FOR PIN [15]" opens the same window's virtual oscilloscope ALONE over that
    //     window (OpenVirtualScopeOn; owner request, 2026-12-08) - the page never shown, closing it going back there.
    //   - "OPEN IN VIRTUAL OSCILLOSCOPE" on a deep capture whose recording is on this computer replays it there, alone over CRT's window,
    //     WITH OR WITHOUT AN OSCILLOSCOPE (OpenBaselineInVirtualScopeAsync; owner request, 2026-12-08: "I know I cannot take a new capture,
    //     but I can work on the virtual data") - "Set view as baseline" there one step of the draft.
    // ###########################################################################################
    public partial class ComponentPane
    {
        // The oscilloscope - the "Oscilloscope" tab's, from the host (TabDrafts.UseScope). Null: no capture is offered.
        internal IBaselineScope? Scope { get; set; }

        // Where "Capture from oscilloscope pin-by-pin"'s window was left, and how to remember it - the host's (UserSettings, set by
        // TabDrafts.Initialize); a test's pane keeps none.
        internal Func<WindowPlace?>? CaptureWindowPlace { get; set; }

        internal Action<WindowPlace>? RememberCaptureWindowPlace { get; set; }

        // As its automatic run's own window.
        internal Func<WindowPlace?>? RunWindowPlace { get; set; }

        internal Action<WindowPlace>? RememberRunWindowPlace { get; set; }

        // "ENTER to start capture" as it was left - from one component's window to the next, while CRT runs.
        internal bool EnterToCapture { get; set; }

        // "Say the pins out loud", and how to remember it - the host's (UserSettings, set by TabDrafts.Initialize); a test's pane keeps it
        // while it lives, unchecked at first, so a round of its beeps as it did.
        internal Func<bool>? SaysPinsSetting { get; set; }

        internal Action<bool>? RememberSaysPins { get; set; }

        private bool thisSaysPins;

        internal bool SaysPins
        {
            get => this.SaysPinsSetting?.Invoke() ?? this.thisSaysPins;
            set
            {
                this.thisSaysPins = value;
                this.RememberSaysPins?.Invoke(value);
            }
        }

        // "Deep capture" or "Image capture", as last chosen in the window - deep while the oscilloscope offers it, until chosen otherwise.
        internal bool CaptureDeep { get; set; } = true;

        // For a test: the screen of CRT's window the capture window opens over - its working area and scaling - in place of the
        // headless platform's one large screen.
        internal (PixelRect WorkingArea, double Scaling)? CaptureWindowScreenForTests { get; set; }

        private BaselineCaptureWindow? thisCaptureWindow;

        // The window to follow the baselines once the files being added are in the draft (FollowRowsInBaselineRun).
        private bool thisBaselineRunFollowWanted;

        internal BaselineCaptureWindow? CaptureWindowForTests => this.thisCaptureWindow;

        // Called with where a capture waits, as it is written - for a test.
        internal Action<string>? CaptureWrittenForTests { get; set; }

        // ---- what the window reads of the component shown -------------------------------------

        internal string ShownLabel => this.thisLabel;

        internal string ShownRegion => this.thisRegion;

        internal string ShownTitle => this.TitleText.Text ?? this.thisLabel;

        internal bool BoardHasRegions => this.thisBoardHasRegions;

        // The region a new baseline goes in - what the window shows a pin with none as, before it is captured.
        internal string RegionForCapturedBaseline => this.RegionForNewBaseline();

        internal IReadOnlyList<ComponentPaneBaselineRow> BaselineRows => this.thisBaselines;

        // The pins a run can go round - the pane's pins, the datasheet's CRT holds of the chip, and the baselines.
        internal IReadOnlyList<BaselineRunPin> RunPins()
        {
            List<ComponentPinEntry> pins = this.thisPins.Select(row => row.ToEntry()).ToList();
            ComponentEntry? shown = this.ShownComponent();
            DatasheetPinout? datasheet = shown is null ? null : DatasheetPins.PinoutOf(shown, pins);

            return BaselineRunPins.Of(this.PackageBox.Text, pins, datasheet?.Pins, this.thisBaselines.Select(row => row.Committed).ToList());
        }

        // The component's case drawn on `drawing`, as its "Pinout" page draws it.
        internal void ShowCaseOn(PinoutDrawing drawing)
        {
            ArgumentNullException.ThrowIfNull(drawing);

            List<ComponentPinEntry> pins = this.thisPins.Select(row => row.ToEntry()).ToList();
            ComponentEntry? shown = this.ShownComponent();

            drawing.Show(this.PackageBox.Text ?? string.Empty, pins, shown is null ? null : DatasheetPins.PinoutOf(shown, pins)?.Logic);
        }

        // Where a file of the board lies - the draft's, else the published board's - null when it is nowhere on this machine.
        internal string? ResolveFileOfBoard(string? file)
        {
            if (this.thisSession is not { } session || string.IsNullOrWhiteSpace(file))
            {
                return null;
            }

            string draftFolder = DraftFolderLayout.GetBoardFolder(session.DraftsRoot, session.ExcelDataFile);
            return DraftFileResolver.Resolve(DataManager.DataRoot, draftFolder, file, session.ExcelDataFile);
        }

        // Where the picture of `entry` lies: its recording, to be drawn, when that is on this machine, else its image.
        internal string? ResolvePictureOf(ComponentImageEntry entry) => RecordingPicture.PathOf(entry, this.ResolveFileOfBoard);

        // ---- the window -------------------------------------------------------------------------

        private void OnRunOpenClick(object? sender, RoutedEventArgs e) => this.OpenBaselineCaptureWindow();

        // ###########################################################################################
        // "Capture from oscilloscope pin-by-pin": the window on the component shown, in front of CRT's - the one open brought to the
        // front. Null when there is nothing to capture with or for (said under the title for a component with no pins).
        // ###########################################################################################
        internal BaselineCaptureWindow? OpenBaselineCaptureWindow()
        {
            if (this.Scope is null || this.IsSeveral || this.thisLabel.Length == 0)
            {
                return null;
            }

            if (this.thisCaptureWindow is { IsVirtualScopeAlone: false } open)
            {
                open.Activate();
                return open;
            }

            // The virtual oscilloscope opened alone from the component info window (OpenVirtualScopeOn) goes - the page in its place -
            // unless captures there wait to be set as baselines: it asks about them, and nothing opens (KeepsWaitingCaptures).
            if (this.KeepsWaitingCaptures())
            {
                return null;
            }

            this.CloseBaselineCaptureWindow();

            // A new baseline half filled in stays as it is (code review, 2026-11-21: "Capture again" threw it away): added, it is
            // a line of the window's like any other (FollowRowsInBaselineRun).
            this.CommitHeld();
            this.ShowMessage(null);

            IReadOnlyList<BaselineRunPin> pins = this.RunPins();

            if (pins.Count == 0)
            {
                this.ShowMessage(ComponentPaneWording.RunNoPins);
                return null;
            }

            var window = new BaselineCaptureWindow();

            window.Ended += () =>
            {
                if (ReferenceEquals(this.thisCaptureWindow, window))
                {
                    this.thisCaptureWindow = null;
                }
            };

            this.thisCaptureWindow = window;
            window.Begin(this, pins, this.IsCaptureOffered, this.CaptureWindowPlace?.Invoke(), this.RememberCaptureWindowPlace);

            if (TopLevel.GetTopLevel(this) is Window owner)
            {
                window.Show(owner);
            }
            else
            {
                window.Show();
            }

            return window;
        }

        // ###########################################################################################
        // *** CAPTURES WAITING TO BE SET AS BASELINES HOLD THE PANE ON THEIR COMPONENT (code review, 2026-11-22; back since 2026-12-10, when
        // a capture waits again - owner request: "do not set a new baseline image until the user click this "Set as baseline""). *** The
        // window is one of its own, so CRT's stays clickable - and another component, a part of the board, "Table" or a region picked
        // closed it, every capture thrown away unasked: each pin to be probed again. While any waits the host is refused
        // (KeepsItselfOpen) and the window, brought to the front, asks what its own close asks; answered, the person picks again - nothing
        // makes the pick itself. Asking twice brings up one question (BaselineCaptureWindow.AskAboutWaitingCaptures).
        // Another board shown, or the draft discarded, still let them go: neither can be called off.
        // ###########################################################################################
        // `region`: asked for another region to be shown - the one the window's captures were taken in is no reason to hold.
        internal bool KeepsWaitingCaptures(string? region = null)
        {
            if (this.thisCaptureWindow is not { HoldsCaptures: true } window ||
                (region is not null && string.Equals(region.Trim(), window.RunRegion, StringComparison.OrdinalIgnoreCase)))
            {
                return false;
            }

            window.AskAboutWaitingCaptures();
            return true;
        }

        // The window closed by the pane - another board shown, the draft let go of, the component gone or its region taken away by an edit.
        // A capture still waiting to be set as a baseline is thrown away, named in the log (BaselineCaptureWindow.Waiting.cs).
        internal void CloseBaselineCaptureWindow()
        {
            if (this.thisCaptureWindow is { } window)
            {
                this.thisCaptureWindow = null;
                window.LetGo();
            }
        }

        // ###########################################################################################
        // The component's baselines read again (an Undo in the header, another editor's change) or changed in the pane (CommitBaselines -
        // one added, deleted, given another pin or image): the window finds its baselines again - or, the component shown in another
        // region now, it closes, its steps being of the region it opened in.
        // ###########################################################################################
        private void FollowRowsInBaselineRun()
        {
            if (this.thisCaptureWindow is not { } window)
            {
                return;
            }

            // A file on its way into the draft: followed once it is in (AddToDraftAsync), as no picture is read before then -
            // the window read a new baseline's picture while the save moved it (code review, 2026-11-21).
            if (this.thisFilesArriving)
            {
                this.thisBaselineRunFollowWanted = true;
                return;
            }

            if (!string.Equals(window.RunRegion, this.thisRegion, StringComparison.OrdinalIgnoreCase))
            {
                this.CloseBaselineCaptureWindow();
                return;
            }

            window.FollowRows();
        }

        // ###########################################################################################
        // A field of a baseline changed in "Capture from oscilloscope pin-by-pin"'s window and its box left (owner request, 2026-12-06: "I
        // need to be able to overwrite all values manually - or at least these fields: Signal name, Expected reading, Machine state, Note,
        // T/DIV ... V/DIV ... Trigger level ... Region"): the baselines into the draft as the pane commits them - one step, a baseline that
        // would not be one held back with why - and one given another region let go of here, as on the pane's own page.
        // ###########################################################################################
        internal void CommitBaselineEdits()
        {
            if (this.thisSession is null || this.thisShowing || this.IsSeveral || this.thisIsNew)
            {
                return;
            }

            this.CommitBaselines();

            // One moved to another region goes from the page - and its line from the window.
            this.LetGoOfRowsOfOtherRegions();
        }

        // The component renamed, or a name of it changed, in the pane: the window's title and heading say it (code review, 2026-11-22).
        private void ShowNamesInBaselineRun() => this.thisCaptureWindow?.ShowComponentNames();

        // ---- the capture, for the window ----------------------------------------------------------

        private async void OnCaptureBaselineAgainClick(object? sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is Control { Tag: ComponentPaneBaselineRow row })
                {
                    await this.CaptureAgainInWindowAsync(row);
                }
            }
            catch (Exception ex)
            {
                // Nothing may leave an async void handler: App lets such an exception end CRT.
                Logger.Critical($"Capturing an oscilloscope baseline again failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // "CAPTURE AGAIN" on a baseline (owner request, 2026-11-20: "this button should open the "Capture from oscilloscope pin-by-pin"
        // window and go to that pin and capture the image from scope and then show it in this view instead"): the window on that
        // baseline's pin, the oscilloscope set as it was measured, and a capture taken there - waiting to be set as the baseline (owner
        // request, 2026-12-10), then one step "Undo" takes back, its fields to be changed in the window.
        // ###########################################################################################
        internal async Task CaptureAgainInWindowAsync(ComponentPaneBaselineRow row)
        {
            ArgumentNullException.ThrowIfNull(row);

            this.CommitHeld();
            this.ShowMessage(null);

            if (this.OpenBaselineCaptureWindow() is not { } window)
            {
                return;
            }

            // A capture under way there: it is not moved to another pin meanwhile (BaselineCaptureWindow.IsBusy) - brought forward, and
            // why nothing more happens said (code review, 2026-11-22).
            if (window.IsBusy)
            {
                this.ShowMessage(ComponentPaneWording.RunWindowBusy);
                return;
            }

            // A row the window cannot find is one the pane has let go of since it was pressed - said, never a capture somewhere else.
            if (!window.GoToBaseline(row))
            {
                this.ShowMessage(ComponentPaneWording.RunBaselineNotFound);
                return;
            }

            await window.CaptureCurrentAsync();
        }

        // ###########################################################################################
        // "CAPTURE NEW BASELINE FOR PIN [15]" ON THE COMPONENT INFO WINDOW (owner requests, 2026-12-06, and 2026-12-08: "When clicking
        // "Capture new baseline" then it should not go into the "Contribute" tab and the "Capture from oscilloscope pin-by-pin" - you should
        // rather see the "virtual oscilloscope" as its own individual window, that can be called from multiple places ... when I close the
        // virtual oscilloscope, then it returns to the same places as from where it was called"; TabDrafts.CaptureBaselineAsync): the
        // virtual oscilloscope ALONE over `over`, "Capture from oscilloscope pin-by-pin" never shown - on the baseline the popup showed,
        // found among the component's by its pin and its image (else its recording, ComponentImageKinds), else on its pin (the draft has
        // it otherwise: changed since, or the published board shown). Live, nothing captured until asked: each capture there waits to be
        // set as the baseline in the draft, as on the page. `ended` told, with how many captures went in, as it closes. False when nothing
        // could be opened - no oscilloscope, no pin of that name.
        // ###########################################################################################
        internal bool OpenVirtualScopeOn(ComponentImageEntry baseline, Window over, Action<int>? ended)
        {
            ArgumentNullException.ThrowIfNull(baseline);
            ArgumentNullException.ThrowIfNull(over);

            if (this.Scope is null || this.IsSeveral || this.thisLabel.Length == 0)
            {
                return false;
            }

            // One window of the pane's at a time - the one open before goes, unless captures there wait to be set as baselines: it asks
            // about them, and nothing opens (KeepsWaitingCaptures).
            if (this.KeepsWaitingCaptures())
            {
                return false;
            }

            this.CloseBaselineCaptureWindow();
            this.CommitHeld();
            this.ShowMessage(null);

            IReadOnlyList<BaselineRunPin> pins = this.RunPins();

            if (pins.Count == 0)
            {
                return false;
            }

            var window = new BaselineCaptureWindow();

            // It goes with the window it was opened over - the popup closed, nothing stands for it to come back to.
            void OverClosed(object? sender, EventArgs e) => window.LetGo();

            window.Ended += () =>
            {
                over.Closed -= OverClosed;

                if (ReferenceEquals(this.thisCaptureWindow, window))
                {
                    this.thisCaptureWindow = null;
                }

                ended?.Invoke(window.CapturesPut);
            };

            over.Closed += OverClosed;
            this.thisCaptureWindow = window;
            window.OpenAloneOver(over);
            window.Begin(this, pins, this.IsCaptureOffered, null, null);

            ComponentPaneBaselineRow? row = this.thisBaselines.FirstOrDefault(candidate =>
                ComponentVocabulary.IsSamePin(candidate.Committed.Pin, baseline.Pin) &&
                string.Equals(
                    ComponentImageKinds.ImageSourceOf(candidate.Committed).Trim(),
                    ComponentImageKinds.ImageSourceOf(baseline).Trim(),
                    StringComparison.OrdinalIgnoreCase));

            if (!(row is not null && window.GoToBaseline(row)) && !window.GoToPin(baseline.Pin, pickIt: false))
            {
                window.LetGo();
                return false;
            }

            window.OpenRunWindow();
            return true;
        }

        private async void OnOpenBaselineInVirtualScopeClick(object? sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is Control { Tag: ComponentPaneBaselineRow row })
                {
                    await this.OpenBaselineInVirtualScopeAsync(row);
                }
            }
            catch (Exception ex)
            {
                // Nothing may leave an async void handler: App lets such an exception end CRT.
                Logger.Critical($"Opening an oscilloscope baseline in the virtual oscilloscope failed - [{ex}]");
            }
        }

        // ###########################################################################################
        // "OPEN IN VIRTUAL OSCILLOSCOPE" on a deep capture whose recording is on this computer (owner request, 2026-12-08: "when the
        // oscilloscope is not connected (powered off), then I want the possibility to see the virtual oscilloscope and edit the baseline
        // image, if the data is already deep capture. I know I cannot take a new capture, but I can work on the virtual data"): the virtual
        // oscilloscope ALONE over CRT's window, "Capture from oscilloscope pin-by-pin" never shown, the baseline replayed on its screen
        // (BaselineCaptureWindow.ReplayBaselineOnScreenAsync) - zoomed and moved there, "Set view as baseline" one step of the draft. With
        // or without an oscilloscope: one connected captures there as always. False when nothing opened - the row let go of since, or its
        // recording not to be read (said in the log).
        // ###########################################################################################
        internal async Task<bool> OpenBaselineInVirtualScopeAsync(ComponentPaneBaselineRow row)
        {
            ArgumentNullException.ThrowIfNull(row);

            if (this.IsSeveral || this.thisLabel.Length == 0 || TopLevel.GetTopLevel(this) is not Window owner)
            {
                return false;
            }

            this.CommitHeld();
            this.ShowMessage(null);

            // A row held back by that commit, or gone with it, is replayed as the draft has it no more.
            if (!this.thisBaselines.Contains(row))
            {
                this.ShowMessage(ComponentPaneWording.ReplayBaselineGone);
                return false;
            }

            // One window of the pane's at a time - the one open before goes, unless captures there wait to be set as baselines: it asks
            // about them, and nothing opens (KeepsWaitingCaptures).
            if (this.KeepsWaitingCaptures())
            {
                return false;
            }

            this.CloseBaselineCaptureWindow();

            IReadOnlyList<BaselineRunPin> pins = this.RunPins();

            if (pins.Count == 0)
            {
                this.ShowMessage(ComponentPaneWording.RunNoPins);
                return false;
            }

            var window = new BaselineCaptureWindow();

            window.Ended += () =>
            {
                if (ReferenceEquals(this.thisCaptureWindow, window))
                {
                    this.thisCaptureWindow = null;
                }
            };

            this.thisCaptureWindow = window;
            window.OpenAloneOver(owner);
            window.Begin(this, pins, this.IsCaptureOffered, null, null);

            if (!window.GoToBaseline(row) || window.CurrentForTests is not { } target)
            {
                window.LetGo();
                this.ShowMessage(ComponentPaneWording.ReplayBaselineGone);
                return false;
            }

            await window.ReplayBaselineOnScreenAsync(target);

            // Its recording not read after all (gone, or damaged - said in the log), or the window let go of meanwhile: nothing stays open
            // for it, and why is said.
            if (window.RunWindowForTests is null)
            {
                bool wasOurs = ReferenceEquals(this.thisCaptureWindow, window);

                window.LetGo();

                if (wasOurs)
                {
                    this.ShowMessage(ComponentPaneWording.ReplayRecordingNotRead);
                }

                return false;
            }

            return true;
        }

        // ###########################################################################################
        // The oscilloscope's screen and what it is set to, under `anchor`'s "please wait" - kept in the user's own folder until it is
        // in the draft or let go of (ScopeCaptureFiles). Null, with `sayProblem` told why, when nothing came.
        // ###########################################################################################
        internal Task<BaselineScopeCapture?> TakeCaptureAsync(StyledElement anchor, Action<string?> sayProblem) =>
            this.Scope is { } scope
                ? ScopeCaptureFiles.TakeAsync(scope, anchor, sayProblem, this.CaptureWrittenForTests)
                : Task.FromResult<BaselineScopeCapture?>(null);

        // A deep capture kept as TakeCaptureAsync keeps a screen, as a recording with what the pin of that `direction` reads as.
        internal Task<BaselineScopeCapture?> KeepDeepCaptureAsync(DeepTrace trace, string? direction, Action<string?> sayProblem) =>
            ScopeCaptureFiles.KeepDeepAsync(trace, direction, sayProblem, this.CaptureWrittenForTests);

        // ###########################################################################################
        // A capture into `row` - its image and the settings read with it, the rest as it was - or, with no row, a new baseline of `pin`
        // named `signal`, in the region a new baseline goes in. ONE step, the draft saved (AddToDraftAsync), under the "please wait" of
        // `anchor`'s window; the screen kept in the user's folder goes once it is in the draft - and when it could not be, the caller lets
        // it go. The baseline's file name, or null with `sayProblem` told why.
        //
        // *** ONLY WHILE ITS COMPONENT AND ITS BASELINE ARE STILL THE PANE'S (code review, 2026-11-21). *** The window's "please wait"
        // covers the window alone, so CRT's own stays clickable while the capture is copied in: another component shown, or the
        // baselines read again (an "Undo"), and the change - run after the copy - filed it under the component shown by then, or wrote
        // it into a row the pane no longer had. The copy is taken back then, and nothing goes in.
        // ###########################################################################################
        internal async Task<string?> PutCaptureAsync(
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

            string name = ComponentPaneFileNames.ForBaseline(this.thisLabel, pin, signal, capture.Path, this.TakenNames());
            ScopeSettingsReading settings = capture.Settings;

            // A baseline the pane holds back - its pin or signal name emptied - takes nothing into the draft, the capture included: said
            // before anything is copied (code review, 2026-11-21: it read "Accepted", and the draft kept the old).
            if (row is not null && row.ToEntry() is var held && ComponentPaneWording.BaselineProblem(held.Pin, held.Name, name) is { } problem)
            {
                sayProblem(ComponentPaneWording.BaselineHeldBack(problem));
                return null;
            }
            string label = this.thisLabel;
            string region = this.thisRegion;
            DraftSession? session = this.thisSession;

            // The component still the pane's one shown, and on the board - not deleted, nor several picked.
            bool StillThePanes() =>
                ReferenceEquals(this.thisSession, session) &&
                session is not null &&
                !this.IsSeveral &&
                string.Equals(this.thisLabel, label, StringComparison.Ordinal) &&
                string.Equals(this.thisRegion, region, StringComparison.Ordinal) &&
                ComponentPaneEdits.RowShown(session.Content.Board, label, region) is not null &&
                (row is null || this.thisBaselines.Contains(row));

            // The baseline as it is to be, by the rule a capture's settings and reading are read by.
            ComponentImageEntry captured = BaselineSettingWords.Captured(
                row?.ToEntry(), settings, name, pin, signal, machineState, this.RegionForNewBaseline(), capture.Trace is null ? null : name, capture.Reading,
                capture.ThumbnailView);

            bool added = await this.AddToDraftAsync([(capture.Path, name)], _ =>
            {
                if (row is not null)
                {
                    row.File = captured.File;
                    row.Recording = captured.Recording;
                    row.ThumbnailView = captured.ThumbnailView;
                    row.Thumbnail = null;
                    row.TimeDiv = captured.TimeDiv;
                    row.VoltsDiv = captured.VoltsDiv;
                    row.TriggerLevel = captured.TriggerLevelVolts;
                    row.ExpectedReading = captured.ExpectedOscilloscopeReading;
                }
                else
                {
                    ComponentPaneBaselineRow added = ComponentPaneBaselineRow.From(captured);

                    added.CaptureOffered = this.IsCaptureOffered;
                    this.thisBaselines.Add(added);
                }

                this.CommitBaselines();
            }, anchor, sayProblem, StillThePanes);

            if (!added)
            {
                return null;
            }

            this.ShowEmptyLines();
            ScopeCaptureFiles.Delete(capture.Path);
            return name;
        }

        // ###########################################################################################
        // "Set view as baseline" on a baseline in the draft (owner request, 2026-12-02): its picture drawn by `view` - "" as captured - and
        // its T/DIV, V/DIV and trigger level that view's, as they are read beside the picture (owner decision, the same day: "should
        // follow the image displayed initially, as it is what the user will see"). One step of the draft; nothing for a row the pane no
        // longer has. Its thumbnail drawn at once from `trace`, the recording replayed, where it is handed over (owner request, 2026-12-04:
        // "I want it to reflect instantly in the thumbnails") - read from the draft after that all the same.
        // ###########################################################################################
        internal void SetThumbnailView(ComponentPaneBaselineRow row, string view, ScopeSettingsReading settings, DeepTrace? trace = null)
        {
            ArgumentNullException.ThrowIfNull(row);
            ArgumentNullException.ThrowIfNull(settings);

            if (this.thisSession is not { } session || !this.thisBaselines.Contains(row))
            {
                return;
            }

            row.ThumbnailView = view;

            if (trace is not null && RecordingPicture.Of(trace, ComponentPane.ThumbnailWidth, view) is { } drawn)
            {
                row.Thumbnail = drawn;
            }

            row.TimeDiv = BaselineSettingWords.TimeDiv(settings.TimeDivSeconds) ?? row.TimeDiv;
            row.VoltsDiv = BaselineSettingWords.VoltsDiv(settings.VoltsDivVolts) ?? row.VoltsDiv;
            row.TriggerLevel = BaselineSettingWords.TriggerLevel(settings.TriggerLevelVolts) ?? row.TriggerLevel;
            this.CommitBaselines();

            // Drawn anew, the one before standing until then.
            this.TrackPreviewLoad(this.LoadThumbnailAsync(
                row, DataManager.DataRoot, DraftFolderLayout.GetBoardFolder(session.DraftsRoot, session.ExcelDataFile), session.ExcelDataFile));
        }
    }
}
