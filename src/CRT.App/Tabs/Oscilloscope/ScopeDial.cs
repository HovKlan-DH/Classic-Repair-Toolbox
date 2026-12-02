using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Styling;
using Handlers.Geometry;

namespace CRT
{
    // ###########################################################################################
    // A KNOB OF AN OSCILLOSCOPE'S SCREEN (owner request, 2026-11-30: "experiment with the toggles as virtual pads and dials"; the
    // three under the live screen of "Capture from oscilloscope pin-by-pin"): turned by the mouse wheel - a step a notch - or by dragging up and down, up being more (DialTurns says
    // how far). Turned raises the steps; what they change is the window's. The knob is drawn turning with them, its
    // marker a twentieth of a turn a step. Its colors are fixed per theme.
    // ###########################################################################################
    public sealed class ScopeDial : Control
    {
        private const double DegreesPerStep = 18;

        private double thisWheelCarried;
        private double thisDragCarried;
        private double thisLastDragY;
        private bool thisDragging;
        private bool thisPointedAt;
        private int thisTurns;

        public ScopeDial()
        {
            this.Width = 68;
            this.Height = 68;
            this.Cursor = new Cursor(StandardCursorType.SizeNorthSouth);
            this.ActualThemeVariantChanged += (_, _) => this.InvalidateVisual();

            // Off, it is drawn faded, as an inactive button is.
            this.PropertyChanged += (_, e) =>
            {
                if (e.Property == InputElement.IsEffectivelyEnabledProperty)
                {
                    this.InvalidateVisual();
                }
            };
        }

        // Steps turned: more than 0 up, less than 0 down.
        public event EventHandler<int>? Turned;

        protected override void OnPointerWheelChanged(PointerWheelEventArgs e)
        {
            base.OnPointerWheelChanged(e);
            this.Turn(DialTurns.Take(ref this.thisWheelCarried, e.Delta.Y, DialTurns.WheelPerStep));
            e.Handled = true;
        }

        protected override void OnPointerPressed(PointerPressedEventArgs e)
        {
            base.OnPointerPressed(e);
            if (!e.GetCurrentPoint(this).Properties.IsLeftButtonPressed)
            {
                return;
            }

            this.thisDragging = true;
            this.thisDragCarried = 0;
            this.thisLastDragY = e.GetPosition(this).Y;
            e.Pointer.Capture(this);
            e.Handled = true;
        }

        protected override void OnPointerMoved(PointerEventArgs e)
        {
            base.OnPointerMoved(e);
            if (!this.thisDragging)
            {
                return;
            }

            double y = e.GetPosition(this).Y;
            this.Turn(DialTurns.Take(ref this.thisDragCarried, this.thisLastDragY - y, DialTurns.DragPixelsPerStep));
            this.thisLastDragY = y;
        }

        protected override void OnPointerReleased(PointerReleasedEventArgs e)
        {
            base.OnPointerReleased(e);
            this.thisDragging = false;
            e.Pointer.Capture(null);
        }

        protected override void OnPointerCaptureLost(PointerCaptureLostEventArgs e)
        {
            base.OnPointerCaptureLost(e);
            this.thisDragging = false;
        }

        protected override void OnPointerEntered(PointerEventArgs e)
        {
            base.OnPointerEntered(e);
            this.thisPointedAt = true;
            this.InvalidateVisual();
        }

        protected override void OnPointerExited(PointerEventArgs e)
        {
            base.OnPointerExited(e);
            this.thisPointedAt = false;
            this.InvalidateVisual();
        }

        private void Turn(int steps)
        {
            if (steps == 0)
            {
                return;
            }

            this.thisTurns += steps;
            this.InvalidateVisual();
            this.Turned?.Invoke(this, steps);
        }

        public override void Render(DrawingContext context)
        {
            bool dark = this.ActualThemeVariant == ThemeVariant.Dark;
            var center = new Point(this.Bounds.Width / 2, this.Bounds.Height / 2);
            double radius = Math.Min(this.Bounds.Width, this.Bounds.Height) / 2 - 4;
            if (radius <= 4)
            {
                return;
            }

            using DrawingContext.PushedState faded = context.PushOpacity(this.IsEffectivelyEnabled ? 1 : 0.4);

            // A soft shadow under it, then the knob lit from above.
            context.DrawEllipse(new SolidColorBrush(Color.FromArgb(dark ? (byte)110 : (byte)55, 0, 0, 0)), null, center + new Point(0, 2), radius + 1, radius + 1);
            var body = new LinearGradientBrush
            {
                StartPoint = new RelativePoint(0.5, 0, RelativeUnit.Relative),
                EndPoint = new RelativePoint(0.5, 1, RelativeUnit.Relative),
                GradientStops =
                {
                    new GradientStop(Color.Parse(dark ? "#4A525D" : "#FFFFFF"), 0),
                    new GradientStop(Color.Parse(dark ? "#22272E" : "#D7DCE2"), 1),
                },
            };
            string edge = this.thisPointedAt || this.thisDragging ? (dark ? "#F2C230" : "#A86F00") : (dark ? "#5A636E" : "#A3ABB5");
            context.DrawEllipse(body, new Pen(new SolidColorBrush(Color.Parse(edge)), 1.5), center, radius, radius);

            // The grip round its rim and its marker, turning with it.
            double turned = this.thisTurns * DegreesPerStep;
            var grip = new Pen(new SolidColorBrush(Color.Parse(dark ? "#6B7480" : "#9AA3AE")), 1);
            for (int i = 0; i < 24; i++)
            {
                double angle = (turned + i * 15) * Math.PI / 180;
                var direction = new Point(Math.Sin(angle), -Math.Cos(angle));
                context.DrawLine(grip, center + direction * (radius - 6), center + direction * (radius - 2));
            }

            double markerAngle = turned * Math.PI / 180;
            var marker = new Point(Math.Sin(markerAngle), -Math.Cos(markerAngle));
            var markerPen = new Pen(new SolidColorBrush(Color.Parse(dark ? "#F2C230" : "#A86F00")), 3.5, lineCap: PenLineCap.Round);
            context.DrawLine(markerPen, center + marker * (radius * 0.25), center + marker * (radius - 10));
        }
    }
}
