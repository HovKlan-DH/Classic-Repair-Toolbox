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
    // too - with "As captured", "Pause" and what it triggers on under it. "Set view as thumbnail" only tells its host (ThumbnailWanted).
    // ###########################################################################################
    public partial class ScopeReplayPanel : UserControl
    {
        private readonly ScopeReplayPlayer thisPlayer;

        public ScopeReplayPanel()
        {
            this.InitializeComponent();

            // All of it from the start, so that nothing in the screen moves as its first values come.
            this.ScreenView.ControlValues = VirtualScopeWording.ControlValues(null, null, null, null);
            this.ScreenView.Readings = VirtualScopeWording.Readings(null);

            this.thisPlayer = new ScopeReplayPlayer(() => [this.ScreenView], () => null)
            {
                IsOutOfSight = () => TopLevel.GetTopLevel(this) is Window { WindowState: WindowState.Minimized },
            };
            this.thisPlayer.Wire(this.ScreenView);
            this.thisPlayer.ViewShown += (_, _) => this.ShowView();
            this.thisPlayer.PauseChanged += (_, _) => this.PauseButton.Content = this.thisPlayer.IsPaused ? "Play" : "Pause";
            this.ScreenView.ControlTurned += (control, times) => this.thisPlayer.Turn(control, times);
            this.ScreenView.TriggerTypePicked += type => this.thisPlayer.PickTriggerType(type);
            this.PulsePicker.PulsePicked += (_, pulse) => this.thisPlayer.PickPulse(pulse);
            this.PulsePicker.PulseUpWanted += (_, high) => this.thisPlayer.PickPulseUp(high);
        }

        // The view on the screen is wanted as the picture of it - as text ("" as captured) and what it is set to.
        internal event Action<string, ScopeSettingsReading>? ThumbnailWanted;

        internal DeepTrace? Trace => this.thisPlayer.Trace;

        internal ReplayView? View => this.thisPlayer.View;

        // `trace` replayed, starting with the view its picture is drawn by.
        internal void Play(DeepTrace trace, string? view) => this.thisPlayer.Start(trace, view);

        internal void Stop() => this.thisPlayer.Stop();

        // A key of the component info window's - and Space, which pauses it and plays it on. False for any other.
        internal bool TakeKey(Key key)
        {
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
