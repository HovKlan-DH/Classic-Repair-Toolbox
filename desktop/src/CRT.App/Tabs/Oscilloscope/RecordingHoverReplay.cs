using System;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // A BASELINE'S PICTURE THAT REPLAYS ITS RECORDING WHILE THE POINTER IS OVER IT (owner request, 2026-12-04: "I only want to see the one
    // thumbnail selected as baseline - when I hover it, it can do the replay"): laid over the picture in the panel that holds it, the screen
    // alone - no controls, no readings - played as "Capture from oscilloscope pin-by-pin" plays one (ScopeReplayPlayer), and gone again as
    // the pointer leaves. It takes no pointer of its own: its panel's press is the panel's (a click replays it on the window's own screen).
    // Nothing for a baseline whose recording is not on this computer - its picture stays.
    // ###########################################################################################
    public sealed class RecordingHoverReplay : Panel
    {
        private readonly VirtualScopeView thisScreen = new() { IsVisible = false, IsHitTestVisible = false };
        private readonly ScopeReplayPlayer thisPlayer;
        private InputElement? thisHost;
        private bool thisIsPointedAt;
        private int thisAsk;

        public RecordingHoverReplay()
        {
            this.IsHitTestVisible = false;
            this.Children.Add(this.thisScreen);
            this.thisPlayer = new ScopeReplayPlayer(() => [this.thisScreen], () => null)
            {
                IsOutOfSight = () => !this.thisScreen.IsVisible || TopLevel.GetTopLevel(this) is Window { WindowState: WindowState.Minimized },
                ScreenOnly = true,
            };
        }

        // ###########################################################################################
        // The recording replayed and the view it starts with - null where there is none to replay. Asked each time the pointer comes, and
        // answered only while it is still there; set anew, a replay going stops.
        // ###########################################################################################
        internal Func<Task<(DeepTrace Trace, string? View)?>>? Recording
        {
            get => this.thisRecording;
            set
            {
                if (!ReferenceEquals(value, this.thisRecording))
                {
                    this.thisRecording = value;
                    this.StopReplay();

                    if (this.thisIsPointedAt)
                    {
                        _ = this.StartAsync();
                    }
                }
            }
        }

        private Func<Task<(DeepTrace Trace, string? View)?>>? thisRecording;

        internal bool IsReplayingForTests => this.thisScreen.IsVisible;

        internal DeepTrace? TraceForTests => this.thisPlayer.Trace;

        internal VirtualScopeView ScreenForTests => this.thisScreen;

        // The pointer over its panel, or gone - what the panel's own pointer events say.
        internal Task PointAsync(bool pointed)
        {
            this.thisIsPointedAt = pointed;

            if (!pointed)
            {
                this.StopReplay();
                return Task.CompletedTask;
            }

            return this.StartAsync();
        }

        protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
        {
            base.OnAttachedToVisualTree(e);
            this.thisHost = this.Parent as InputElement;

            if (this.thisHost is not null)
            {
                this.thisHost.PointerEntered += this.OnHostEntered;
                this.thisHost.PointerExited += this.OnHostExited;
            }
        }

        protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
        {
            base.OnDetachedFromVisualTree(e);

            if (this.thisHost is not null)
            {
                this.thisHost.PointerEntered -= this.OnHostEntered;
                this.thisHost.PointerExited -= this.OnHostExited;
                this.thisHost = null;
            }

            this.thisIsPointedAt = false;
            this.StopReplay();
        }

        // ###########################################################################################
        // The screen where the picture is: a recording's picture is drawn in RecordingStill's shape and shown whole (Stretch="Uniform"), so
        // the screen takes that shape, as large as fits, in the middle - over the picture, not the room round it.
        // ###########################################################################################
        protected override Size ArrangeOverride(Size finalSize)
        {
            double heightOfWidth = RecordingStill.HeightOfWidth;
            double width = Math.Min(finalSize.Width, finalSize.Height / heightOfWidth);
            var size = new Size(Math.Max(0, width), Math.Max(0, width * heightOfWidth));

            this.thisScreen.Arrange(new Rect(
                new Point((finalSize.Width - size.Width) / 2, (finalSize.Height - size.Height) / 2), size));
            return finalSize;
        }

        private void OnHostEntered(object? sender, PointerEventArgs e) => _ = this.PointAsync(true);

        private void OnHostExited(object? sender, PointerEventArgs e) => _ = this.PointAsync(false);

        private async Task StartAsync()
        {
            int ask = ++this.thisAsk;

            if (this.thisRecording is not { } recording || await recording() is not { } replayed || ask != this.thisAsk || !this.thisIsPointedAt)
            {
                return;
            }

            this.thisScreen.IsVisible = true;
            this.thisPlayer.Start(replayed.Trace, replayed.View);
        }

        private void StopReplay()
        {
            this.thisAsk++;
            this.thisPlayer.Stop();
            this.thisScreen.IsVisible = false;
        }
    }
}
