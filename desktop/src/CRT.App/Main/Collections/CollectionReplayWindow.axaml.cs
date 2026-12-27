using System;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using Handlers.Theming;

namespace CRT
{
    // ###########################################################################################
    // A DEEP CAPTURE OF A COLLECTION, REPLAYED (owner request, 2026-12-03; ScopeReplayPanel): opened by its thumbnail in the collection's
    // window, and one for all of them - another capture clicked is shown in it. What it is of stands over it, "Set view as thumbnail"
    // has its collection draw its picture by the view on the screen (CollectionWindow.Replay.cs), and it opens where it was left.
    // ###########################################################################################
    public partial class CollectionReplayWindow : Window
    {
        private readonly KeptWindowPlace thisPlace;

        private Action<WindowPlace>? thisRememberPlace;

        public CollectionReplayWindow()
        {
            this.InitializeComponent();

            this.thisPlace = new KeptWindowPlace(this);
            this.Replay.ThumbnailWanted += (view, settings) => this.ThumbnailWanted?.Invoke(view, settings);
            this.Closing += (_, _) => this.thisRememberPlace?.Invoke(this.thisPlace.Current());
            this.Closed += (_, _) => this.Replay.Stop();

            // Before a button's: a key of the replay is the replay's, wherever the keyboard is - but for the keys a button is pressed by.
            this.AddHandler(KeyDownEvent, this.OnKey, RoutingStrategies.Tunnel);
        }

        // The view on the screen wanted as the capture's picture.
        internal event Action<string, ScopeSettingsReading>? ThumbnailWanted;

        // The capture shown, by its recording's checksum - its picture's changes with its view.
        internal string RecordingSha256 { get; private set; } = string.Empty;

        // Before it is shown: where it was left.
        internal void UsePlace(WindowPlace? place, Action<WindowPlace>? remember)
        {
            this.thisRememberPlace = remember;

            if (place is not null)
            {
                this.thisPlace.Use(place, ownerScreen: null);
            }
        }

        // `line` what it is of, marked for BoldRuns.
        internal void Play(string recordingSha256, string title, string line, DeepTrace trace, string? view)
        {
            this.RecordingSha256 = recordingSha256;
            this.Title = title;
            BoldRuns.ShowMarked(this.CaptureText, line);
            this.Say(string.Empty);
            this.Replay.Play(trace, view);
        }

        internal void Say(string text) => this.StatusText.Text = text;

        internal string? StatusForTests => this.StatusText.Text;

        private void OnKey(object? sender, KeyEventArgs e)
        {
            if (e.KeyModifiers != KeyModifiers.None)
            {
                return;
            }

            if (e.Key == Key.Escape)
            {
                this.Close();
                e.Handled = true;
            }
            else if (!(e.Key == Key.Space && e.Source is Button) && this.Replay.TakeKey(e.Key))
            {
                e.Handled = true;
            }
        }

        private void OnCloseClick(object? sender, RoutedEventArgs e) => this.Close();
    }
}
