using System;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // A RECORDING REPLAYED, WITH NO OSCILLOSCOPE (owner request, 2026-12-03: deep captures in "the "oscilloscope collections""): the screen,
    // its settings and readings in it, played by ScopeReplayPlayer - the very replay of "Capture from oscilloscope pin-by-pin", its keys
    // too - with "As captured", "Pause" and what it triggers on under it. "Set view as thumbnail" only tells its host (ThumbnailWanted),
    // and is there only where the host can set it (OffersThumbnail - not the component info window's, which only shows; owner request,
    // 2026-12-08). Its steps are the host's oscilloscope model's where it has one (Model), and every view turned to is told (ViewChanged) -
    // the component info window sets the oscilloscope connected to it (owner request, 2026-12-08: "when I change a setting on the virtual
    // scope, I want it to sync that change to my oscilloscope also, so it is aligned") - and there it starts paused (StartsPaused). How it
    // is replayed stands on a line of its own, what the mouse does beside the buttons (owner report, the same day: the line was cut short).
    // A deep capture whose recording is not on this computer is shown as its picture as data has it, locked (ShowStill).
    // ###########################################################################################
    public partial class ScopeReplayPanel : UserControl
    {
        private readonly ScopeReplayPlayer thisPlayer;

        // A recording being started: its first view is no change of anybody's.
        private bool thisStarting;

        public ScopeReplayPanel()
        {
            this.InitializeComponent();

            // All of it from the start, so that nothing in the screen moves as its first values come.
            this.ScreenView.ControlValues = VirtualScopeWording.ControlValues(null, null, null, null);
            this.ScreenView.Readings = VirtualScopeWording.Readings(null);

            this.thisPlayer = new ScopeReplayPlayer(() => [this.ScreenView], () => this.Model?.Invoke())
            {
                IsOutOfSight = () => TopLevel.GetTopLevel(this) is Window { WindowState: WindowState.Minimized },
            };
            this.thisPlayer.Wire(this.ScreenView);
            this.thisPlayer.ViewShown += (_, _) =>
            {
                this.ShowView();

                if (!this.thisStarting)
                {
                    this.ViewChanged?.Invoke();
                }
            };
            this.thisPlayer.PauseChanged += (_, _) => this.PauseButton.Content = this.thisPlayer.IsPaused ? "Play" : "Pause";
            this.ScreenView.ControlTurned += (control, times) => this.thisPlayer.Turn(control, times);
            this.ScreenView.TriggerTypePicked += type => this.thisPlayer.PickTriggerType(type);
            this.PulsePicker.PulsePicked += (_, pulse) => this.thisPlayer.PickPulse(pulse);
            this.PulsePicker.PulseUpWanted += (_, high) => this.thisPlayer.PickPulseUp(high);
        }

        // The view on the screen is wanted as the picture of it - as text ("" as captured) and what it is set to.
        internal event Action<string, ScopeSettingsReading>? ThumbnailWanted;

        // The view turned to - by a control, a key, the wheel, a drag, "As captured" or a double-click - never as a recording starts.
        internal event Action? ViewChanged;

        // The oscilloscope model whose steps its times and volts per division are turned through - null, the usual 1-2-5.
        internal Func<OscilloscopeEntry?>? Model { get; set; }

        // "Set view as thumbnail" offered - true unless the host only shows the replay.
        internal bool OffersThumbnail
        {
            get => this.SetThumbnailButton.IsVisible;
            set => this.SetThumbnailButton.IsVisible = value;
        }

        // The screen itself - where the wheel zooms the replay; beside it the host's.
        internal Control Screen => this.ScreenView;

        internal DeepTrace? Trace => this.thisPlayer.Trace;

        internal ReplayView? View => this.thisPlayer.View;

        // Started paused, on the trace its picture shows - "Play" or a click on the screen plays it (the component info window's; owner
        // request, 2026-12-08: "always start paused - then the user can either click "Play" or with mouseclick in image, to play it").
        internal bool StartsPaused { get; set; }

        internal bool IsPaused => this.thisPlayer.IsPaused;

        // Whether it shows a deep capture as its picture as data has it, nothing turning (ShowStill).
        internal bool IsStill => this.ScreenView.IsLocked;

        // `trace` replayed, starting with the view its picture is drawn by.
        internal void Play(DeepTrace trace, string? view)
        {
            this.Lock(false);
            this.thisStarting = true;

            try
            {
                this.thisPlayer.Start(trace, view);

                if (this.StartsPaused)
                {
                    this.thisPlayer.Pause(true);
                }
            }
            finally
            {
                this.thisStarting = false;
            }
        }

        internal void Stop()
        {
            this.thisPlayer.Stop();
            this.Lock(false);
        }

        // ###########################################################################################
        // A DEEP CAPTURE WHOSE RECORDING IS NOT ON THIS COMPUTER, as its picture as data has it (owner request, 2026-12-08; RecordingScreens):
        // the very screen, its controls saying its settings and its readings what it measured - LOCKED, as there is no more of it to show
        // than that: nothing played, turned, zoomed or moved (VirtualScopeView.IsLocked), no buttons, and the line saying why.
        // ###########################################################################################
        internal void ShowStill(RecordingScreens.Read screen)
        {
            ArgumentNullException.ThrowIfNull(screen);

            this.thisPlayer.Stop();
            this.Lock(true);

            (ReplayView view, double moment) = ReplayView.OfPicture(screen.Trace, screen.View);
            this.ScreenView.ControlValues = VirtualScopeWording.ControlValues(
                view.TriggerLevel, view.SecondsPerDivision, view.VoltsPerDivision, view.OffsetFor(screen.Trace.Channel),
                VirtualScopeWording.TriggerTypeOf(string.Empty, view.TriggerSlope, view.Pulse));
            this.ScreenView.Readings = VirtualScopeWording.Readings(screen.Measured);
            this.ScreenView.ShowDeep(screen.Trace, view, moment);
        }

        private void Lock(bool locked)
        {
            this.ScreenView.IsLocked = locked;
            this.ButtonsPanel.IsVisible = !locked;
            this.LineText.Text = locked ? VirtualScopeWording.StillLine : this.thisPlayer.Line;
            this.HintText.Text = locked ? VirtualScopeWording.StillHint : VirtualScopeWording.ReplayHint;
        }

        // A key of the component info window's - and Space, which pauses it and plays it on. False for any other.
        internal bool TakeKey(Key key)
        {
            if (this.IsStill)
            {
                return false;
            }

            if (key == Key.Space)
            {
                this.thisPlayer.Pause(!this.thisPlayer.IsPaused);
                return true;
            }

            return VirtualScopeKeys.ControlOf(key) is VirtualScopeControl control && this.thisPlayer.Turn(control);
        }

        private void ShowView()
        {
            this.LineText.Text = this.thisPlayer.Line;
            this.PulsePicker.Show(this.thisPlayer.View!.Pulse);
        }

        private void OnSetThumbnailClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisPlayer.Picture() is { } picture)
            {
                this.ThumbnailWanted?.Invoke(picture.View, picture.Settings);
            }
        }

        private void OnAsCapturedClick(object? sender, RoutedEventArgs e) => this.thisPlayer.ShowAsCaptured();

        private void OnPauseClick(object? sender, RoutedEventArgs e) => this.thisPlayer.Pause(!this.thisPlayer.IsPaused);
    }
}
