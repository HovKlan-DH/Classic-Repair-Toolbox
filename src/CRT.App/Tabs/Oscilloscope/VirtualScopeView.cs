using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Handlers.Geometry;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // AN OSCILLOSCOPE'S SCREEN DRAWN BY CRT (owner request, 2026-11-30) - live, or a recording replayed: its raw points on a grid of
    // square divisions, the trace, its 0 V marker on the left, the trigger's level on the right and its moment on top - so a
    // reading looks the same whichever oscilloscope took it. Where everything stands is VirtualScopeGeometry's, its colors
    // ScopeScreenColors. Drawn again for every frame Show hands it; Avalonia draws at most once a screen refresh.
    //
    // A RECORDING IS ONE LONG TRACE (DeepTrace, ShowDeep) drawn by a view of its own (ReplayView): its time and volts per
    // division and trigger level in place of the captured ones - the trace kept at its position in divisions. A column of the
    // screen stands for as many points as fall in it - drawn as the least to the most of them (DeepTrace.TryMinMax), so a
    // glitch of one point among thousands still shows - and, zoomed in to two points a column or fewer, point by point. Each
    // frame is drawn around a trigger of its own (DeepReplay), one trace at a time.
    //
    // While a recording is shown, A DRAG ON THE SCREEN MOVES THROUGH TIME (Panned, in divisions) and the wheel over it zooms
    // (Zoomed, in steps) - CanMove says when; the window turns both into the view.
    // ###########################################################################################
    public sealed class VirtualScopeView : Control
    {
        private VirtualScopeFrame? thisFrame;
        private DeepTrace? thisDeep;
        private double thisDeepTrigger;
        private ReplayView? thisView;

        // The divisions across an empty screen.
        private const int EmptyAcross = 14;

        // The width of a division as last drawn, for a drag in pixels to be divisions; and the drag and wheel under way.
        private double thisDivisionWidth = 1;
        private bool thisDragging;
        private double thisLastDragX;
        private double thisWheelCarried;

        // A trace of the live screen - null for an empty screen.
        public void Show(VirtualScopeFrame? frame)
        {
            this.thisFrame = frame;
            this.thisDeep = null;
            this.thisView = null;
            this.InvalidateVisual();
        }

        // A recording drawn by `view`, around its trigger at `trigger` seconds from the capture's own - a frame of its replay.
        public void ShowDeep(DeepTrace trace, ReplayView view, double trigger)
        {
            this.thisDeep = trace;
            this.thisDeepTrigger = trigger;
            this.thisFrame = null;
            this.thisView = view;
            this.InvalidateVisual();
        }

        // Whether a drag moves through time and the wheel zooms - while a recording is shown.
        public bool CanMove
        {
            get => this.thisCanMove;
            set
            {
                this.thisCanMove = value;
                this.thisDragging = false;
                this.Cursor = value ? new Avalonia.Input.Cursor(Avalonia.Input.StandardCursorType.SizeWestEast) : null;
            }
        }

        private bool thisCanMove;

        // Divisions dragged across: more than 0 to the right.
        public event EventHandler<double>? Panned;

        // Wheel steps over the screen: more than 0 away from the user.
        public event EventHandler<int>? Zoomed;

        protected override void OnPointerPressed(Avalonia.Input.PointerPressedEventArgs e)
        {
            base.OnPointerPressed(e);
            if (this.thisCanMove && e.GetCurrentPoint(this).Properties.IsLeftButtonPressed)
            {
                this.thisDragging = true;
                this.thisLastDragX = e.GetPosition(this).X;
                e.Pointer.Capture(this);
                e.Handled = true;
            }
        }

        protected override void OnPointerMoved(Avalonia.Input.PointerEventArgs e)
        {
            base.OnPointerMoved(e);
            if (!this.thisDragging)
            {
                return;
            }

            double x = e.GetPosition(this).X;
            double divisions = (x - this.thisLastDragX) / Math.Max(1, this.thisDivisionWidth);
            this.thisLastDragX = x;
            if (divisions != 0)
            {
                this.Panned?.Invoke(this, divisions);
            }
        }

        protected override void OnPointerReleased(Avalonia.Input.PointerReleasedEventArgs e)
        {
            base.OnPointerReleased(e);
            this.thisDragging = false;
            e.Pointer.Capture(null);
        }

        protected override void OnPointerCaptureLost(Avalonia.Input.PointerCaptureLostEventArgs e)
        {
            base.OnPointerCaptureLost(e);
            this.thisDragging = false;
        }

        protected override void OnPointerWheelChanged(Avalonia.Input.PointerWheelEventArgs e)
        {
            base.OnPointerWheelChanged(e);
            if (!this.thisCanMove)
            {
                return;
            }

            int steps = DialTurns.Take(ref this.thisWheelCarried, e.Delta.Y, DialTurns.WheelPerStep);
            if (steps != 0)
            {
                this.Zoomed?.Invoke(this, steps);
            }

            e.Handled = true;
        }

        public override void Render(DrawingContext context)
        {
            Palette palette = Palette.Screen;
            var bounds = new Rect(this.Bounds.Size);
            context.FillRectangle(palette.Background, bounds, 6);

            VirtualScopeFrame? frame = this.thisFrame;
            VirtualScopeChannel? first = frame is { Channels.Count: > 0 } ? frame.Channels[0] : null;
            int across = first == null
                ? this.thisDeep?.ScreenDivisions ?? EmptyAcross
                : VirtualScopeGeometry.HorizontalDivisions(first.Volts.Length, first.Settings.Preamble.XIncrement, frame!.Settings.SecondsPerDivision);

            // Room for the 0 V markers on the left, the trigger level's on the right and its moment on top.
            Rect grid = VirtualScopeGeometry.GridIn(bounds.Deflate(new Thickness(30, 22, 22, 10)), across);
            if (grid.Width <= 0 || grid.Height <= 0)
            {
                return;
            }

            this.thisDivisionWidth = grid.Width / across;
            VirtualScopeView.DrawGrid(context, grid, across, palette);
            if (this.thisDeep is { } deep && this.thisView is { } deepView)
            {
                VirtualScopeView.DrawDeepLine(context, deep, deepView, this.thisDeepTrigger, grid, across, palette);
                VirtualScopeView.DrawDeepMarkers(context, deep, deepView, grid, across, palette);
                return;
            }

            if (frame == null)
            {
                return;
            }

            VirtualScopeSettings settings = frame.Settings;

            using (context.PushClip(grid))
            {
                foreach (VirtualScopeChannel channel in frame.Channels)
                {
                    VirtualScopeView.DrawTrace(
                        context,
                        channel.Volts,
                        channel.Settings.Preamble,
                        settings.TimeOffset,
                        settings.SecondsPerDivision,
                        channel.Settings.Offset,
                        channel.Settings.VoltsPerDivision,
                        grid,
                        across,
                        palette.Channel(channel.Settings.Number));
                }
            }

            foreach (VirtualScopeChannelSettings channel in frame.Channels.Select(shown => shown.Settings))
            {
                double zeroVolts = VirtualScopeGeometry.YOf(0, channel.Offset, channel.VoltsPerDivision, grid);
                VirtualScopeView.DrawChannelMarker(context, grid.Left, zeroVolts, channel.Number, palette);

                if (settings.TriggerLevel is double level && VirtualScopeView.IsTriggerOf(settings, channel))
                {
                    double y = VirtualScopeGeometry.YOf(level, channel.Offset, channel.VoltsPerDivision, grid);
                    VirtualScopeView.Triangle(context, palette.Trigger, new Point(grid.Right + 2, y), new Point(grid.Right + 13, y - 7), new Point(grid.Right + 13, y + 7));
                }
            }

            VirtualScopeView.DrawTriggerMoment(context, VirtualScopeGeometry.XOf(0, settings.TimeOffset, settings.SecondsPerDivision, grid, across), grid, palette);
        }

        private static void DrawTriggerMoment(DrawingContext context, double triggerX, Rect grid, Palette palette)
        {
            if (triggerX >= grid.Left && triggerX <= grid.Right)
            {
                VirtualScopeView.Triangle(context, palette.Trigger, new Point(triggerX - 7, grid.Top - 13), new Point(triggerX + 7, grid.Top - 13), new Point(triggerX, grid.Top - 3));
            }
        }

        // ###########################################################################################
        // A deep capture's trace by its view, around the trigger at `trigger` seconds: every column of the grid the least to
        // the most of the points in it, or - two points a column or fewer - the points themselves.
        // ###########################################################################################
        private static void DrawDeepLine(DrawingContext context, DeepTrace deep, ReplayView view, double trigger, Rect grid, int across, Palette palette)
        {
            double offset = view.OffsetFor(deep.Channel);
            double voltsPerDivision = view.VoltsPerDivision;
            double secondsPerPixel = view.SecondsPerDivision * across / grid.Width;
            double middle = trigger + view.TimeOffset;
            double leftSeconds = middle - view.SecondsPerDivision * across / 2;
            double Y(byte code) => Math.Clamp(VirtualScopeGeometry.YOf(deep.VoltsOf(code), offset, voltsPerDivision, grid), grid.Top, grid.Bottom);

            var geometry = new StreamGeometry();
            using (StreamGeometryContext figure = geometry.Open())
            {
                bool open = false;
                if (secondsPerPixel / deep.Preamble.XIncrement <= 2)
                {
                    long first = Math.Max(0, deep.IndexAt(leftSeconds) - 1);
                    long last = Math.Min(deep.Count - 1, deep.IndexAt(leftSeconds + secondsPerPixel * grid.Width) + 1);
                    for (long i = first; i <= last; i++)
                    {
                        var point = new Point(
                            VirtualScopeGeometry.XOf(deep.SecondsAt(i), middle, view.SecondsPerDivision, grid, across),
                            Y(deep.Codes[i]));
                        if (!open)
                        {
                            figure.BeginFigure(point, false);
                            open = true;
                        }
                        else
                        {
                            figure.LineTo(point);
                        }
                    }
                }
                else
                {
                    int columns = (int)Math.Ceiling(grid.Width);
                    for (int column = 0; column < columns; column++)
                    {
                        double from = leftSeconds + column * secondsPerPixel;
                        if (!deep.TryMinMax(deep.IndexAt(from), deep.IndexAt(from + secondsPerPixel) + 1, out byte least, out byte most))
                        {
                            if (open)
                            {
                                figure.EndFigure(false);
                                open = false;
                            }

                            continue;
                        }

                        double x = grid.Left + column + 0.5;
                        if (!open)
                        {
                            figure.BeginFigure(new Point(x, Y(most)), false);
                            open = true;
                        }
                        else
                        {
                            figure.LineTo(new Point(x, Y(most)));
                        }

                        figure.LineTo(new Point(x, Y(least)));
                    }
                }

                if (open)
                {
                    figure.EndFigure(false);
                }
            }

            using (context.PushClip(grid))
            {
                context.DrawGeometry(null, palette.Channel(deep.Channel.Number), geometry);
            }
        }

        // A deep capture's 0 V and trigger markers, as a snapshot's - the trigger's moment where every frame has its own.
        private static void DrawDeepMarkers(DrawingContext context, DeepTrace deep, ReplayView view, Rect grid, int across, Palette palette)
        {
            double offset = view.OffsetFor(deep.Channel);
            double zeroVolts = VirtualScopeGeometry.YOf(0, offset, view.VoltsPerDivision, grid);
            VirtualScopeView.DrawChannelMarker(context, grid.Left, zeroVolts, deep.Channel.Number, palette);
            if (view.TriggerLevel is double level && VirtualScopeView.IsTriggerOf(deep.Settings, deep.Channel))
            {
                double y = VirtualScopeGeometry.YOf(level, offset, view.VoltsPerDivision, grid);
                VirtualScopeView.Triangle(context, palette.Trigger, new Point(grid.Right + 2, y), new Point(grid.Right + 13, y - 7), new Point(grid.Right + 13, y + 7));
            }

            VirtualScopeView.DrawTriggerMoment(context, VirtualScopeGeometry.XOf(0, view.TimeOffset, view.SecondsPerDivision, grid, across), grid, palette);
        }

        private static void DrawGrid(DrawingContext context, Rect grid, int across, Palette palette)
        {
            double division = grid.Width / across;
            for (int i = 1; i < across; i++)
            {
                double x = grid.Left + i * division;
                context.DrawLine(palette.GridPen, new Point(x, grid.Top), new Point(x, grid.Bottom));
            }

            for (int j = 1; j < VirtualScopeGeometry.VerticalDivisions; j++)
            {
                double y = grid.Top + j * division;
                context.DrawLine(palette.GridPen, new Point(grid.Left, y), new Point(grid.Right, y));
            }

            // The middle lines, with a mark every fifth of a division.
            context.DrawLine(palette.AxisPen, new Point(grid.Center.X, grid.Top), new Point(grid.Center.X, grid.Bottom));
            context.DrawLine(palette.AxisPen, new Point(grid.Left, grid.Center.Y), new Point(grid.Right, grid.Center.Y));
            for (int k = 1; k < across * 5; k++)
            {
                double x = grid.Left + k * division / 5;
                context.DrawLine(palette.AxisPen, new Point(x, grid.Center.Y - 3), new Point(x, grid.Center.Y + 3));
            }

            for (int k = 1; k < VirtualScopeGeometry.VerticalDivisions * 5; k++)
            {
                double y = grid.Top + k * division / 5;
                context.DrawLine(palette.AxisPen, new Point(grid.Center.X - 3, y), new Point(grid.Center.X + 3, y));
            }

            context.DrawRectangle(null, palette.AxisPen, grid);
        }

        // Whether the trigger is this channel's - Rigol's "CHAN1" for channel 1.
        private static bool IsTriggerOf(VirtualScopeSettings settings, VirtualScopeChannelSettings channel) =>
            settings.TriggerSource.EndsWith(channel.Number.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);

        private static void DrawTrace(
            DrawingContext context,
            double[] volts,
            WaveformPreamble preamble,
            double timeOffset,
            double secondsPerDivision,
            double offset,
            double voltsPerDivision,
            Rect grid,
            int across,
            Pen pen)
        {
            if (volts.Length < 2)
            {
                return;
            }

            var geometry = new StreamGeometry();
            using (StreamGeometryContext figure = geometry.Open())
            {
                for (int i = 0; i < volts.Length; i++)
                {
                    double x = VirtualScopeGeometry.XOf(preamble.SecondsAt(i), timeOffset, secondsPerDivision, grid, across);
                    double y = VirtualScopeGeometry.YOf(volts[i], offset, voltsPerDivision, grid);
                    y = Math.Clamp(y, grid.Top, grid.Bottom);
                    if (i == 0)
                    {
                        figure.BeginFigure(new Point(x, y), false);
                    }
                    else
                    {
                        figure.LineTo(new Point(x, y));
                    }
                }

                figure.EndFigure(false);
            }

            context.DrawGeometry(null, pen, geometry);
        }

        private static void DrawChannelMarker(DrawingContext context, double gridLeft, double y, int number, Palette palette)
        {
            IBrush fill = palette.Channel(number).Brush!;
            var geometry = new StreamGeometry();
            using (StreamGeometryContext figure = geometry.Open())
            {
                figure.BeginFigure(new Point(gridLeft - 24, y - 8), true);
                figure.LineTo(new Point(gridLeft - 7, y - 8));
                figure.LineTo(new Point(gridLeft - 1, y));
                figure.LineTo(new Point(gridLeft - 7, y + 8));
                figure.LineTo(new Point(gridLeft - 24, y + 8));
                figure.EndFigure(true);
            }

            context.DrawGeometry(fill, null, geometry);
            var text = new FormattedText(
                number.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
                new Typeface(FontFamily.Default, FontStyle.Normal, FontWeight.Bold), 12, palette.Background);
            context.DrawText(text, new Point(gridLeft - 15 - text.Width / 2, y - text.Height / 2));
        }

        private static void Triangle(DrawingContext context, IBrush fill, Point a, Point b, Point c)
        {
            var geometry = new StreamGeometry();
            using (StreamGeometryContext figure = geometry.Open())
            {
                figure.BeginFigure(a, true);
                figure.LineTo(b);
                figure.LineTo(c);
                figure.EndFigure(true);
            }

            context.DrawGeometry(fill, null, geometry);
        }

        private sealed class Palette
        {
            // One trace color - channel 1's, the only channel read (VirtualScopeReader).
            public static readonly Palette Screen = new();

            private readonly Pen thisChannel = new(new SolidColorBrush(ScopeScreenColors.Channel1), 1.6, lineJoin: PenLineJoin.Round);

            public IBrush Background { get; } = new SolidColorBrush(ScopeScreenColors.Background);

            public Pen GridPen { get; } = new(new SolidColorBrush(ScopeScreenColors.Grid), 1);

            public Pen AxisPen { get; } = new(new SolidColorBrush(ScopeScreenColors.Axis), 1);

            public IBrush Trigger { get; } = new SolidColorBrush(ScopeScreenColors.Trigger);

            public Pen Channel(int number) => this.thisChannel;
        }
    }
}
