using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.ComponentModel;

namespace CRT
{
    // ###########################################################################################
    // A line of the window's list: a step of the run - its pin, its checkbox, its baseline (null for a new one not captured yet), the
    // baseline the run started from, and what it shows of them, said to the window as its checkbox changes.
    // ###########################################################################################
    public sealed class BaselineCaptureTarget : INotifyPropertyChanged
    {
        private readonly Action thisPickedChanged;
        private ComponentPaneBaselineRow? thisRow;
        private bool thisIsNext;

        internal BaselineCaptureTarget(BaselineRunStep step, Action pickedChanged)
        {
            this.Step = step;
            this.thisPickedChanged = pickedChanged;
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        public BaselineRunStep Step { get; }

        public string Label => ComponentPaneWording.RunTargetLabel(this.Step);

        public string StateText => ComponentPaneWording.RunTargetState(this.Step);

        // Captured in this window - in the draft.
        public bool IsCaptured => this.Step.IsCaptured;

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

        // The deep capture of it taken in this window - replayed while its step is captured; null for a screen, or none.
        internal DeepTrace? Trace { get; private set; }

        // Captured again in this run, from a baseline it had: its fields say what they were.
        internal bool IsComparable => this.Step.IsCaptured && this.Step.IsUpdate;

        // Captured, in the draft as `file` - a deep capture's `trace` replayed from memory while its line is shown.
        internal void Captured(string file, DeepTrace? trace)
        {
            this.Step.Captured(file);
            this.Trace = trace;
            this.ShowPictures();
        }

        // How the oscilloscope was set for its baseline: "100us, 2V, 1.25V".
        public string Settings => this.thisRow is null ? string.Empty : ComponentPaneWording.RunSettings(this.thisRow.Committed);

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
