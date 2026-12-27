using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.ComponentModel;

namespace CRT
{
    // ###########################################################################################
    // A line of the window's list: a step of the run - its pin, its checkbox, its baseline (null for a new one not captured yet), the
    // baseline the run started from, and what it shows of them, said to the window as its checkbox changes. AND THE CAPTURE OF IT THAT
    // WAITS TO BE SET AS ITS BASELINE (owner request, 2026-12-10: "do not set a new baseline image until the user click this "Set as
    // baseline" ... Until this is clicked then I want to see the old baseline image as-is"; asked, "Waits, not in the draft"): in the
    // user's own folder, the draft keeping the baseline it had, until "Set view as baseline" puts it in - or it is thrown away.
    // ###########################################################################################
    public sealed class BaselineCaptureTarget : INotifyPropertyChanged
    {
        private readonly Action thisPickedChanged;
        private ComponentPaneBaselineRow? thisRow;
        private bool thisIsNext;

        // The deep capture set as its baseline in this window - replayed while its step is captured; null for a screen, or none.
        private DeepTrace? thisSetTrace;

        // The baseline as it stood when the capture waiting was taken - a setting changed in its fields since is the person's, for it
        // (WithSettingsTyped).
        private ComponentImageEntry? thisWaitingFrom;

        // The baseline as it stood when a capture FIRST began to wait on it - captured again meanwhile included - its settings put back as
        // what waits is thrown away (PutBackSettingsTyped).
        private ComponentImageEntry? thisBeforeWaiting;

        internal BaselineCaptureTarget(BaselineRunStep step, Action pickedChanged)
        {
            this.Step = step;
            this.thisPickedChanged = pickedChanged;
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        public BaselineRunStep Step { get; }

        public string Label => ComponentPaneWording.RunTargetLabel(this.Step);

        public string StateText => ComponentPaneWording.RunTargetState(this.Step, this.IsWaiting);

        // Captured in this window - in the draft (its check in the list).
        public bool IsCaptured => this.Step.IsCaptured;

        // A capture taken in this window, waiting to be set as its baseline - null with none.
        internal BaselineScopeCapture? Waiting { get; private set; }

        internal bool IsWaiting => this.Waiting is not null;

        // Captured in this window - set as its baseline, or waiting to be: what a round, the screen and the case count as captured.
        internal bool IsCapturedHere => this.IsWaiting || this.Step.IsCaptured;

        public bool IsNext => this.thisIsNext;

        public bool IsNotPicked => !this.Step.IsPicked;

        // Whether the baseline the draft has now has a picture - its image or its recording.
        internal bool HasBaselinePicture => this.thisRow is { } row && ComponentImageKinds.ImageSourceOf(row.Committed).Length > 0;

        // The checkbox: picked to capture.
        public bool IsPicked
        {
            get => this.Step.IsPicked;
            set
            {
                if (this.SetPicked(value))
                {
                    this.thisPickedChanged();
                }
            }
        }

        public ComponentPaneBaselineRow? Row
        {
            get => this.thisRow;
            set
            {
                if (!ReferenceEquals(this.thisRow, value))
                {
                    this.thisRow = value;
                    this.Raise(nameof(this.Row));
                }

                this.Raise(nameof(this.Settings));
                this.Raise(nameof(this.HasSettings));
            }
        }

        // The baseline as the run started - null for a pin that had none. Its values are what a capture's fields say they were.
        internal ComponentImageEntry? BeforeEntry { get; init; }

        // The deep capture of it taken in this window that the screen shows: the one waiting, else the one set - null for a screen, or none.
        internal DeepTrace? Trace => this.Waiting is { } waiting ? waiting.Trace : this.thisSetTrace;

        // The view a capture of it taken here is replayed from: the one waiting's - CRT's pick in a round by the probe - else its baseline's.
        internal string? ShownView => this.Waiting is { } waiting ? waiting.ThumbnailView : this.thisRow?.Committed.ThumbnailView;

        // Captured again in this run, from a baseline it had: its fields say what they were.
        internal bool IsComparable => this.Step.IsCaptured && this.Step.IsUpdate;

        // Captured, in the draft as `file` - a deep capture's `trace` replayed from memory while its line is shown; nothing waits any more.
        internal void Captured(string file, DeepTrace? trace)
        {
            this.Step.Captured(file);
            this.thisSetTrace = trace;
            this.Waiting = null;
            this.thisWaitingFrom = null;
            this.thisBeforeWaiting = null;
            this.ShowPictures();
        }

        // ###########################################################################################
        // `capture` waiting to be set as its baseline - in place of any waiting before it, which is handed back for the caller to let go of.
        // ###########################################################################################
        internal BaselineScopeCapture? Wait(BaselineScopeCapture capture)
        {
            ArgumentNullException.ThrowIfNull(capture);

            BaselineScopeCapture? before = this.Waiting;

            if (before is null)
            {
                this.thisBeforeWaiting = this.thisRow?.Committed;
            }

            this.Waiting = capture;
            this.thisWaitingFrom = this.thisRow?.Committed;
            this.ShowPictures();
            return ReferenceEquals(before, capture) ? null : before;
        }

        // The capture waiting taken away - handed back for the caller to let go of; null with none.
        internal BaselineScopeCapture? TakeWaiting()
        {
            BaselineScopeCapture? waiting = this.Waiting;

            this.Waiting = null;
            this.thisWaitingFrom = null;
            this.thisBeforeWaiting = null;
            this.ShowPictures();
            return waiting;
        }

        // ###########################################################################################
        // *** SETTINGS TYPED WHILE A CAPTURE WAITED GO BACK AS IT IS THROWN AWAY (code review loop, fifth round, 2026-12-11). *** What is
        // typed in the fields while one waits is the capture's (WithSettingsTyped, and the screen says it so) - but the fields are the
        // baseline's, which the draft keeps meanwhile: thrown away, the old picture was left saying the capture's T/DIV, V/DIV or trigger
        // level. Each changed since the first capture began to wait is set back in its field, for the caller to commit as ONE step; true
        // when any was. Called before TakeWaiting, which forgets the baseline as it stood.
        // ###########################################################################################
        internal bool PutBackSettingsTyped()
        {
            if (this.thisBeforeWaiting is not { } before || this.thisRow is not { } row)
            {
                return false;
            }

            bool changed = false;

            if (!IsSame(before.TimeDiv, row.TimeDiv))
            {
                row.TimeDiv = before.TimeDiv ?? string.Empty;
                changed = true;
            }

            if (!IsSame(before.VoltsDiv, row.VoltsDiv))
            {
                row.VoltsDiv = before.VoltsDiv ?? string.Empty;
                changed = true;
            }

            if (!IsSame(before.TriggerLevelVolts, row.TriggerLevel))
            {
                row.TriggerLevel = before.TriggerLevelVolts ?? string.Empty;
                changed = true;
            }

            return changed;
        }

        // ###########################################################################################
        // *** THE BASELINE'S OWN VIEW SET WHILE A CAPTURE WAITS IS THE BASELINE'S (code review loop, 2026-12-11). *** "Set view as
        // baseline" on the current and active baseline replayed sets its view and, with it, its T/DIV, V/DIV and trigger level - a change
        // of the baseline, never a setting typed for the capture: taken as one, the capture set left out the oscilloscope's reading, and
        // thrown away it put the three back under the new view. So the baseline as it now stands is the one both measure from.
        // ###########################################################################################
        internal void BaselineChangedOnItsOwn()
        {
            if (this.Waiting is null)
            {
                return;
            }

            this.thisWaitingFrom = this.thisRow?.Committed;
            this.thisBeforeWaiting = this.thisRow?.Committed;
        }

        // ###########################################################################################
        // *** AN IMAGE CAPTURE'S SETTINGS TYPED WHILE IT WAITS ARE THE PERSON'S (a fourth code review, 2026-12-11). *** Its fields are
        // the baseline's, which the draft keeps meanwhile: a T/DIV, V/DIV or trigger level changed there since `capture` was taken is what
        // the person corrected it to, so the oscilloscope's reading of it is left out and the baseline keeps it as it goes in
        // (BaselineSettingWords.Captured) - it went into the old baseline and was written over by the reading. A deep capture's settings
        // are its view's.
        // ###########################################################################################
        internal BaselineScopeCapture WithSettingsTyped(BaselineScopeCapture capture)
        {
            ArgumentNullException.ThrowIfNull(capture);

            if (capture.Trace is not null || this.thisWaitingFrom is not { } from || this.thisRow?.Committed is not { } now)
            {
                return capture;
            }

            ScopeSettingsReading read = capture.Settings;

            return capture with
            {
                Settings = new ScopeSettingsReading(
                    IsSame(from.TimeDiv, now.TimeDiv) ? read.TimeDivSeconds : null,
                    IsSame(from.VoltsDiv, now.VoltsDiv) ? read.VoltsDivVolts : null,
                    IsSame(from.TriggerLevelVolts, now.TriggerLevelVolts) ? read.TriggerLevelVolts : null),
            };
        }

        private static bool IsSame(string? before, string? now) =>
            string.Equals(before?.Trim() ?? string.Empty, now?.Trim() ?? string.Empty, StringComparison.OrdinalIgnoreCase);

        // How the oscilloscope was set for its baseline: "100us, 2V, 1.25V".
        public string Settings => this.thisRow is null ? string.Empty : ComponentPaneWording.RunSettings(this.thisRow.Committed);

        // Over the screen: the settings the capture waiting would give its baseline - each the oscilloscope's, a value it did not answer
        // or typed since the baseline's as it is, by the very rule it goes in by (BaselineSettingWords.Captured) - else its baseline's.
        internal string ScreenSettings => this.Waiting is { } waiting
            ? ComponentPaneWording.RunSettings(BaselineSettingWords.Captured(
                this.thisRow?.Committed, this.WithSettingsTyped(waiting).Settings, waiting.Path, this.Step.PinText, this.Step.Name, string.Empty, string.Empty))
            : this.Settings;

        public bool HasSettings => this.Settings.Length > 0;

        // Picked or not, without telling the window - a quick pick tells it once, after them all.
        internal bool SetPicked(bool picked)
        {
            if (this.Step.IsPicked == picked)
            {
                return false;
            }

            this.Step.IsPicked = picked;
            this.Raise(nameof(this.IsPicked));
            this.Raise(nameof(this.IsNotPicked));
            return true;
        }

        internal void ShowState(bool isNext)
        {
            this.thisIsNext = isNext;
            this.Raise(nameof(this.IsNext));
            this.Raise(nameof(this.IsCaptured));
            this.Raise(nameof(this.StateText));
        }

        // What the line shows of its baseline changed - captured, read again.
        internal void ShowPictures()
        {
            this.Raise(nameof(this.Settings));
            this.Raise(nameof(this.HasSettings));
            this.Raise(nameof(this.IsCaptured));
            this.Raise(nameof(this.StateText));
        }

        internal void ShowLabel() => this.Raise(nameof(this.Label));

        private void Raise(string name) => this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }

    // A key of the window's and what it does, along its foot.
    public sealed record BaselineCaptureKey(string Keys, string What);
}
