using System;
using Avalonia.Controls;
using Avalonia.Layout;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // THE PULSE TRIGGERED ON, PICKED (owner requests, 2026-12-03: "A pulse-width trigger would be the most useful one to add for a replay"):
    // high or low, shorter or longer than, and the width, turned by its two buttons or the wheel - there only while a pulse is triggered on.
    // Which kind of trigger it is, a rising edge, a falling one or a pulse, is picked in the screen's own "Trigger type" (owner request,
    // 2026-12-04: "the 3 trigger types should be moved to there, and also be something that can be set by the scope" - three buttons here,
    // "TriggerPicker", until then): so this is the pulse's alone, the replay's or - live - the oscilloscope's, which its host sets.
    // ###########################################################################################
    public sealed class PulsePicker : StackPanel
    {
        private readonly Button thisHigh = new() { Content = "High" };
        private readonly Button thisLow = new() { Content = "Low" };
        private readonly Button thisShorter = new() { Content = "shorter" };
        private readonly Button thisLonger = new() { Content = "longer" };
        private readonly Button thisLess = new() { Content = "-", MinWidth = 28, HorizontalContentAlignment = HorizontalAlignment.Center };
        private readonly TextBlock thisThan = new() { Text = "than", VerticalAlignment = VerticalAlignment.Center };
        private readonly Button thisMore = new() { Content = "+", MinWidth = 28, HorizontalContentAlignment = HorizontalAlignment.Center };
        private readonly TextBlock thisWidth = new() { Width = 52, TextAlignment = Avalonia.Media.TextAlignment.Center, VerticalAlignment = VerticalAlignment.Center };

        private PulseTrigger? thisShown;
        private double thisWheel;

        public PulsePicker()
        {
            this.Orientation = Orientation.Horizontal;
            this.Spacing = 6;
            this.IsVisible = false;
            this.Children.Add(new TextBlock { Text = "Pulse", VerticalAlignment = VerticalAlignment.Center, Classes = { "Small" } });
            this.Children.Add(PulsePicker.Joined(this.thisHigh, this.thisLow));
            this.Children.Add(PulsePicker.Joined(this.thisShorter, this.thisLonger));
            this.Children.Add(new StackPanel
            {
                Orientation = Orientation.Horizontal,
                Spacing = 6,
                Children = { this.thisThan, this.thisLess, this.thisWidth, this.thisMore },
            });
            ToolTip.SetTip(this.thisLess, "A shorter time");
            ToolTip.SetTip(this.thisMore, "A longer time");

            this.thisHigh.Click += (_, _) => this.PulseUpWanted?.Invoke(this, true);
            this.thisLow.Click += (_, _) => this.PulseUpWanted?.Invoke(this, false);
            this.thisShorter.Click += (_, _) => this.PickPulse(pulse => pulse with { Longer = false });
            this.thisLonger.Click += (_, _) => this.PickPulse(pulse => pulse with { Longer = true });
            this.thisLess.Click += (_, _) => this.PickPulse(pulse => pulse.Stepped(-1));
            this.thisMore.Click += (_, _) => this.PickPulse(pulse => pulse.Stepped(1));
            this.PointerWheelChanged += (_, e) =>
            {
                int steps = DialTurns.Take(ref this.thisWheel, e.Delta.Y, DialTurns.WheelPerStep);
                this.PickPulse(pulse => pulse.Stepped(steps));
                e.Handled = true;
            };
        }

        // Another pulse picked, or its width turned.
        public event EventHandler<PulseTrigger>? PulsePicked;

        // The other way up: the host says which width it starts with.
        public event EventHandler<bool>? PulseUpWanted;

        internal (Button High, Button Low, Button Shorter, Button Longer, Button Less, Button More) PulsePartsForTests =>
            (this.thisHigh, this.thisLow, this.thisShorter, this.thisLonger, this.thisLess, this.thisMore);

        internal string WidthForTests => this.thisWidth.Text ?? string.Empty;

        // ###########################################################################################
        // The pulse triggered on - none, and nothing is shown.
        // ###########################################################################################
        public void Show(PulseTrigger? pulse)
        {
            this.thisShown = pulse;
            this.IsVisible = pulse is not null;

            if (pulse is not null)
            {
                this.thisHigh.Classes.Set("Selected", pulse.High);
                this.thisLow.Classes.Set("Selected", !pulse.High);
                this.thisShorter.Classes.Set("Selected", !pulse.Longer);
                this.thisLonger.Classes.Set("Selected", pulse.Longer);
                this.thisWidth.Text = VirtualScopeWording.PulseWidth(pulse.Seconds);
            }
        }

        private void PickPulse(Func<PulseTrigger, PulseTrigger> turned)
        {
            if (this.thisShown is { } pulse && turned(pulse) is var next && next != pulse)
            {
                this.PulsePicked?.Invoke(this, next);
            }
        }

        private static StackPanel Joined(params Button[] buttons)
        {
            var panel = new StackPanel { Orientation = Orientation.Horizontal };

            foreach (Button button in buttons)
            {
                button.Classes.Add("Segment");
                panel.Children.Add(button);
            }

            buttons[0].Classes.Add("First");
            buttons[^1].Classes.Add("Last");
            return panel;
        }
    }
}
