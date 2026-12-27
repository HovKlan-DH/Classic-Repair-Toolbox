using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Handlers.DataHandling;
using Handlers.Geometry;
using Handlers.Oscilloscope;

namespace CRT
{
    // The wheel turned over a recording's screen: `Steps` of the time per division, more than 0 longer, `Pointed` divisions right of the
    // screen's middle - where the zoom is about.
    public readonly record struct ScopeZoom(int Steps, double Pointed);

    // ###########################################################################################
    // AN OSCILLOSCOPE'S SCREEN DRAWN BY CRT (owner request, 2026-11-30) - live, or a recording replayed: its raw points on a dotted grid,
    // the trace with a soft halo, its 0 V marker on the left, the trigger's level on the right and its moment on top, the value of
    // every line of the grid along its axes (ScopeAxes) - so a
    // reading looks the same whichever oscilloscope took it. Where everything stands is VirtualScopeGeometry's and ScopePanelGeometry's, its
    // colors ScopeScreenColors (the owner's pick of six looks, 2026-12-03: "Bench + Soft lines + Glow"). Drawn again for every frame Show
    // hands it; Avalonia draws at most once a screen refresh.
    //
    // A RECORDING IS ONE LONG TRACE (DeepTrace, ShowDeep) drawn by a view of its own (ReplayView): its time and volts per
    // division and trigger level in place of the captured ones - the trace kept at its position in divisions. A column of the
    // screen stands for as many points as fall in it - drawn as the least to the most of them (DeepTrace.TryMinMax), so a
    // glitch of one point among thousands still shows - and, zoomed in to two points a column or fewer, point by point. Each
    // frame is drawn around a trigger of its own (DeepReplay), one trace at a time.
    //
    // While a recording is shown, A DRAG ON THE SCREEN MOVES THROUGH TIME (Panned, in divisions, and PanEnded), the wheel zooms WHERE THE
    // POINTER IS, a step a notch (Zoomed, with the pointer's place; owner request, 2026-12-04 - about the trigger in the middle until then), a
    // click - no drag - pauses it or plays it on (Clicked) and a double-click asks for it as captured, the two clicks of it taking each other
    // back - CanMove says when; the window turns each into the view. The trigger's moment stands where its view puts it (ReplayView.TimeOffset),
    // and off the screen, a marker at the edge it is past points to it. A LINE ACROSS AND
    // ONE DOWN STAND WHERE THE POINTER IS, a pixel each in a dark casing, with what the trace measures there (ReplayCursor) and the moment and
    // the volts of the pointer's own place on the axes (owner requests, 2026-12-02 and 2026-12-03) - SNAPPED, as finely as ScopeSnap says, in a
    // box always as wide as it can need. A pointer lying still on the screen as a recording comes points at nothing until it moves.
    //
    // LIVE THE SAME (owner request, 2026-12-04: "When I am in "live view" ... I would like the same controls to work - e.g. zoom etc. and then
    // it should reflect on scope. Also, I would like to see the same panel for the numbers"): the crosshair reads the screen's own points
    // (DeepTrace.OfLive), frame after frame, and the wheel turns the oscilloscope's time per division (ControlTurned) - there is no time
    // offset to drag to.
    //
    // OVER THE GRAPH ITS CONTROLS, UNDER IT THE TRACE'S READINGS (ControlValues, Readings; owner requests, 2026-12-03: "incorporate these
    // controls into the "scope image, above the status numbers" - dials under it and a row of LED displays until then): a control is turned by
    // the wheel over it, by a drag up or down, or pressed on its upper half up and its lower half down (ControlTurned).
    //
    // A PART OF ITS TIME IS SELECTED WITH SHIFT AND A DRAG, live and replayed (Selected, Selection; owner request, 2026-12-04: "When I hold down
    // SHIFT, then I want to see a highlighted/selected area, and then the bottom row of data should show data for this selected area only.
    // Also, I would like somehow to see the selected time span"): a band of its own color under the trace, its span written at its top, the
    // readings' frames in its color while they measure it - the host's to say - and the time outside it darkened over the trace, so it stands
    // out however thick the trace is. A click with SHIFT lets go of it.
    //
    // ITS 0 V MARKER IS DRAGGED UP AND DOWN, and the trigger level's too (owner requests, 2026-12-02) - their controls turned - or
    // turned by the wheel over it - live as well, where the window moves the oscilloscope's own and they are drawn where they are
    // moved to (DraggedMarker). Live, where the screen itself is not dragged, the level is taken hold of anywhere along its line - a
    // discreet dashed line under the trace, all of its color while pointed at (owner request, 2026-12-04). Off the screen, a marker stands
    // at its edge. Beside the trigger's moment: which way it triggers.
    //
    // LOCKED (IsLocked; owner request, 2026-12-08: "it should not be possible to change T/DIV etc. in this case, as it does not have more
    // data to show"), it shows a deep capture as its picture as data has it, its recording not on this computer: its controls greyed out
    // with no arrows, and nothing on it takes the pointer - no crosshair, drag, marker or wheel, which the window then has.
    // ###########################################################################################
    public sealed class VirtualScopeView : Control
    {
        private VirtualScopeFrame? thisFrame;
        private DeepTrace? thisDeep;
        private double thisDeepTrigger;
        private ReplayView? thisView;

        // The divisions across an empty screen.
        private const int EmptyAcross = 14;

        // A press that has moved less than this is a click.
        private const double DragFrom = 4;

        // The press on the screen, a drag once it has moved; and where the pointer is, null off the screen and until it moves.
        private Point? thisPressedAt;
        private bool thisDragging;
        private double thisLastDragX;
        private Point? thisPointer;

        // Whether the press before was a click: a double-click is two of them - a drag begun again at once where the last one began is none,
        // or a second drag would put the replay back as captured.
        private bool thisLastWasClick;

        // The marker pointed at, the one dragged up and down, where the pointer was, and what of a step it has carried.
        private Marker thisPointedMarker;
        private Marker thisMoving;
        private double thisLastMarkerY;
        private double thisMarkerCarried;
        private double thisMarkerWheel;

        // The control pointed at and whether its upper half, the one pressed, and what of a step its wheel and its drag have carried.
        private (int Index, bool Up)? thisPointedControl;
        private (int Index, bool Up)? thisPressedControl;
        private double thisControlWheel;
        private double thisControlCarried;
        private double thisLastControlY;
        private bool thisControlDragged;
        private readonly DraggedMarker thisDraggedZero = new();
        private readonly DraggedMarker thisDraggedLevel = new();

        private enum Marker
        {
            None,
            Zero,
            Level,
        }

        // A selection being drawn with SHIFT: where it began, in seconds from the trigger, where it was pressed and whether it has been dragged
        // since - and whether SHIFT is held with the pointer over the grid.
        private double? thisSelectingFrom;
        private double thisSelectPressedX;
        private bool thisSelectDragged;
        private bool thisShiftOverGrid;

        private readonly Avalonia.Input.Cursor thisSelectCursor = new(Avalonia.Input.StandardCursorType.Cross);
        private readonly Avalonia.Input.Cursor thisMoveCursor = new(Avalonia.Input.StandardCursorType.SizeWestEast);
        private readonly Avalonia.Input.Cursor thisControlCursor = new(Avalonia.Input.StandardCursorType.Hand);
        private readonly Avalonia.Input.Cursor thisZeroCursor = new(Avalonia.Input.StandardCursorType.SizeNorthSouth);

        // A trace of the live screen - null for an empty screen.
        public void Show(VirtualScopeFrame? frame)
        {
            // Frame after frame of the live screen the crosshair stays.
            if (frame is null || this.thisDeep is not null)
            {
                this.PointAt(null);
            }

            this.thisFrame = frame;
            this.thisDeep = null;
            this.thisView = null;
            this.InvalidateVisual();
        }

        // A recording drawn by `view`, around its trigger at `trigger` seconds from the capture's own - a frame of its replay.
        public void ShowDeep(DeepTrace trace, ReplayView view, double trigger)
        {
            if (!ReferenceEquals(this.thisDeep, trace))
            {
                this.PointAt(null);
            }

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
                if (value == this.thisCanMove)
                {
                    return;
                }

                this.PointAt(null);
                this.thisCanMove = value;
                this.LetGo();
                this.Cursor = value ? this.thisMoveCursor : null;
            }
        }

        private bool thisCanMove;

        // ###########################################################################################
        // NOTHING ON IT TURNS (owner request, 2026-12-08: "it should not be possible to change T/DIV etc. in this case, as it does not have
        // more data to show"): a deep capture shown as its picture as data has it, its recording not on this computer (RecordingScreen) - its
        // controls greyed out with no arrows, no crosshair, no marker or control taking the pointer, and the wheel left to the window.
        // ###########################################################################################
        public bool IsLocked
        {
            get => this.thisIsLocked;
            set
            {
                if (value == this.thisIsLocked)
                {
                    return;
                }

                this.PointAt(null);
                this.PointAtMarker(Marker.None);
                this.LetGo();
                this.thisIsLocked = value;
                this.Cursor = null;
                this.InvalidateVisual();
            }
        }

        private bool thisIsLocked;

        // How much of their ink its controls keep while it is locked.
        private const double LockedControlsOpacity = 0.4;

        // What its controls say, in the order of VirtualScopeWording.ControlNames - none, no controls.
        public IReadOnlyList<string> ControlValues
        {
            get => this.thisControlValues;
            set
            {
                if (!value.SequenceEqual(this.thisControlValues))
                {
                    this.thisControlValues = value;
                    this.InvalidateVisual();
                }
            }
        }

        private IReadOnlyList<string> thisControlValues = [];

        // A control turned, so many steps.
        public event Action<VirtualScopeControl, int>? ControlTurned;

        // A kind of trigger picked in "Trigger type" - its place in VirtualScopeWording.TriggerTypes: a rising edge, a falling one, a pulse.
        public event Action<int>? TriggerTypePicked;

        // In the order of VirtualScopeWording.ControlNames - "Trigger type" none: its kinds are picked, not turned up and down.
        private static readonly (VirtualScopeControl Up, VirtualScopeControl Down)?[] Controls =
        [
            (VirtualScopeControl.TimeDivLonger, VirtualScopeControl.TimeDivShorter),
            (VirtualScopeControl.VoltsDivUp, VirtualScopeControl.VoltsDivDown),
            (VirtualScopeControl.TriggerLevelUp, VirtualScopeControl.TriggerLevelDown),
            null,
            (VirtualScopeControl.ZeroUp, VirtualScopeControl.ZeroDown),
        ];

        private const int TimeDivControl = 0;
        private const int TriggerLevelControl = 2;
        private const int ZeroControl = 4;

        // What stands under the graph, name and value - none by default.
        public IReadOnlyList<(string Name, string Value)> Readings
        {
            get => this.thisReadings;
            set
            {
                this.thisReadings = value;
                this.InvalidateVisual();
            }
        }

        private IReadOnlyList<(string Name, string Value)> thisReadings = [];

        // The part of the time selected, in seconds from the trigger - from the screen's middle, live - none by default.
        public ScopeSelection? Selection
        {
            get => this.thisSelection;
            set
            {
                if (value != this.thisSelection)
                {
                    this.thisSelection = value;
                    this.InvalidateVisual();
                }
            }
        }

        private ScopeSelection? thisSelection;

        // A part of the time selected with SHIFT, as it is dragged - and null for a click with SHIFT, which lets go of it.
        public event Action<ScopeSelection?>? Selected;

        // Divisions dragged across: more than 0 to the right - and let go of.
        public event EventHandler<double>? Panned;

        public event EventHandler? PanEnded;

        // The wheel turned over the screen, in steps of the time per division - more than 0 longer - and where the pointer was.
        public event EventHandler<ScopeZoom>? Zoomed;

        public event EventHandler? Clicked;

        public event EventHandler? DoubleClicked;

        // A control's upper or lower half, or a drag from it.
        internal Point ControlForTests(int index, bool up) =>
            this.PanelNow().Controls[index] is var place ? new Point(place.Center.X, place.Center.Y + (up ? -1 : 1) * place.Height / 4) : default;

        // The middle of a kind of trigger in "Trigger type".
        internal Point TriggerTypeForTests(int type) => this.KindsNow()[type].Center;

        internal Point? LevelMarkerForTests =>
            this.GridNow(out _) is var grid && this.LevelY(grid) is double y ? VirtualScopeGeometry.LevelMarker(VirtualScopeView.Inside(y, grid), grid, this.Unit).Center : null;

        // Whether the level's line is drawn - on the screen - and in all of its color.
        internal bool IsLevelLineDrawnForTests => this.GridNow(out _) is var grid && this.LevelY(grid) is double y && y >= grid.Top && y <= grid.Bottom;

        internal bool IsLevelLinePointedForTests => this.IsLevelLinePointed;

        // Where the trigger's moment has its dashed line down the grid - null where none is drawn.
        internal double? MomentLineForTests =>
            this.GridNow(out int across) is var grid && this.MomentX(grid, across) is double x && x >= grid.Left && x <= grid.Right ? x : null;

        internal double? LevelDrawnForTests => this.LevelNow();

        internal Point? ZeroMarkerForTests => this.GridNow(out _) is var grid && this.ZeroY(grid) is double y ? VirtualScopeGeometry.ZeroMarker(VirtualScopeView.Inside(y, grid), grid, this.VoltLabelSize).Center : null;

        // Where a recording's trigger stands, in divisions from the middle of the screen - and its marker, at it or at the edge it is past.
        internal double? TriggerDivisionsForTests => this.thisDeep is not null && this.thisView is { } view ? -view.TimeOffset / view.SecondsPerDivision : null;

        internal Point[]? TriggerMarkerForTests =>
            this.thisDeep is not null && this.thisView is { } view && this.GridNow(out int across) is var grid
                ? VirtualScopeGeometry.TriggerMoment(VirtualScopeGeometry.XOf(0, view.TimeOffset, view.SecondsPerDivision, grid, across), grid, this.Unit)
                : null;

        // A place on the screen, in divisions from its middle.
        internal Point PlaceForTests(double divisions)
        {
            Rect grid = this.GridNow(out int across);
            return new Point(grid.Center.X + divisions * grid.Width / across, grid.Center.Y);
        }

        // How high a division is - up to 1.35 times less than it is wide (VirtualScopeGeometry.GridIn).
        internal double DivisionHeightForTests => this.GridNow(out _).Height / this.Down;

        // The span written on the selection, null where none is drawn.
        internal string? SelectionSpanForTests =>
            this.SelectionBand(this.GridNow(out int across), across) is not null && this.TimeBase() is { } time && this.thisSelection is { } selected
                ? VirtualScopeWording.MomentText(selected.Seconds, time.PerDivision)
                : null;

        // What the line at the pointer reads, null with none.
        internal ReplayCursor? CursorForTests => this.CursorIn(this.GridNow(out _), out _);

        // What the line across says, null with none.
        internal string? LevelForTests => this.LevelIn(this.GridNow(out _), out _);

        // What the crosshair's box says, null with none.
        internal IReadOnlyList<string>? CursorLinesForTests =>
            this.CursorIn(this.GridNow(out _), out _) is { } cursor && this.Pointable() is { } shown
                ? VirtualScopeWording.CursorLines(cursor, shown.View.SecondsPerDivision).Select(line => $"{line.Name}: {line.Value}").ToList()
                : null;

        // The width of the crosshair's box, as it was last drawn.
        internal double CursorWidthForTests { get; private set; }

        // How large its markings are.
        private double Unit => VirtualScopeGeometry.MarkingsUnit(this.Bounds.Width);

        private double thisZoomWheel;
        private readonly Stopwatch thisClock = Stopwatch.StartNew();

        private void PointAtMarker(Marker marker, (int Index, bool Up)? control = null)
        {
            Avalonia.Input.Cursor? cursor = control is not null ? this.thisControlCursor
                : marker != Marker.None ? this.thisZeroCursor
                : this.thisSelectingFrom is not null || this.thisShiftOverGrid ? this.thisSelectCursor
                : this.thisCanMove ? this.thisMoveCursor
                : null;

            if (control != this.thisPointedControl)
            {
                this.thisPointedControl = control;
                this.InvalidateVisual();
            }

            if (!ReferenceEquals(cursor, this.Cursor))
            {
                this.Cursor = cursor;
            }

            if (marker != this.thisPointedMarker)
            {
                this.thisPointedMarker = marker;
                this.InvalidateVisual();
            }
        }

        private void PointAt(Point? pointer)
        {
            this.thisPointer = pointer;
            this.InvalidateVisual();
        }

        private void LetGo()
        {
            bool dragged = this.thisDragging;

            this.thisPressedAt = null;
            this.thisDragging = false;
            this.thisSelectingFrom = null;
            this.thisSelectDragged = false;
            this.thisMoving = Marker.None;
            this.thisPressedControl = null;
            this.thisDraggedZero.LetGo(this.thisClock.Elapsed);
            this.thisDraggedLevel.LetGo(this.thisClock.Elapsed);

            if (dragged)
            {
                this.PanEnded?.Invoke(this, EventArgs.Empty);
            }
        }

        protected override void OnPointerPressed(Avalonia.Input.PointerPressedEventArgs e)
        {
            base.OnPointerPressed(e);

            if (this.thisIsLocked)
            {
                return;
            }

            bool isLeft = e.GetCurrentPoint(this).Properties.IsLeftButtonPressed;

            if (isLeft && this.ControlAt(e.GetPosition(this)) is { } control)
            {
                this.thisPressedControl = control;
                this.thisLastControlY = e.GetPosition(this).Y;
                this.thisControlCarried = 0;
                this.thisControlDragged = false;
                e.Pointer.Capture(this);
                e.Handled = true;
                return;
            }

            // SHIFT over the grid: a selection - over the trigger level's line too, live.
            if (isLeft && e.KeyModifiers.HasFlag(Avalonia.Input.KeyModifiers.Shift) &&
                this.GridNow(out int across) is var grid && grid.Contains(e.GetPosition(this)) && this.SecondsAt(e.GetPosition(this).X, grid, across) is double from)
            {
                this.thisSelectingFrom = from;
                this.thisSelectPressedX = e.GetPosition(this).X;
                this.thisSelectDragged = false;
                e.Pointer.Capture(this);
                e.Handled = true;
                return;
            }

            if (isLeft && this.MarkerAt(e.GetPosition(this)) is var marker && marker != Marker.None)
            {
                this.thisMoving = marker;
                this.thisLastMarkerY = e.GetPosition(this).Y;
                this.thisMarkerCarried = 0;
                e.Pointer.Capture(this);
                e.Handled = true;
                return;
            }

            if (this.thisCanMove && isLeft)
            {
                if (e.ClickCount == 2 && this.thisLastWasClick)
                {
                    this.DoubleClicked?.Invoke(this, EventArgs.Empty);
                }

                this.thisPressedAt = e.GetPosition(this);
                this.thisLastDragX = e.GetPosition(this).X;
                e.Pointer.Capture(this);
                e.Handled = true;
            }
        }

        protected override void OnPointerMoved(Avalonia.Input.PointerEventArgs e)
        {
            base.OnPointerMoved(e);

            if (this.thisIsLocked)
            {
                return;
            }

            Point at = e.GetPosition(this);
            Rect grid = this.GridNow(out int across);

            if (this.thisPressedControl is { } control)
            {
                // A kind of trigger is clicked, not dragged.
                if (Controls[control.Index] is not null)
                {
                    int steps = DialTurns.Take(ref this.thisControlCarried, this.thisLastControlY - at.Y, DialTurns.DragPixelsPerStep);
                    this.thisLastControlY = at.Y;
                    this.thisControlDragged |= steps != 0;
                    this.TurnControl(control.Index, steps);
                }

                return;
            }

            this.thisShiftOverGrid = e.KeyModifiers.HasFlag(Avalonia.Input.KeyModifiers.Shift) && grid.Contains(at) && this.TimeBase() is not null;

            if (this.thisSelectingFrom is { } selectedFrom)
            {
                this.PointAtMarker(Marker.None);
                this.PointAt(at);
                this.thisSelectDragged |= Math.Abs(at.X - this.thisSelectPressedX) >= DragFrom;

                if (this.thisSelectDragged && this.SecondsAt(at.X, grid, across) is double to && this.TimeBase() is { } time)
                {
                    this.Selected?.Invoke(ScopeSelection.Between(selectedFrom, to, time.PerDivision));
                }

                return;
            }

            if (this.thisMoving != Marker.None)
            {
                this.MoveMarker(at.Y, grid);
            }
            else
            {
                bool isOverControls = !this.thisDragging && this.thisPressedAt is null;
                (int, bool)? pointed = isOverControls ? this.ControlAt(at) : null;
                this.PointAtMarker(this.thisDragging || pointed is not null || this.thisShiftOverGrid ? Marker.None : this.MarkerAt(at), pointed);
            }

            this.PointAt(at);

            if (!this.thisCanMove)
            {
                return;
            }

            this.thisDragging |= this.thisPressedAt is { } pressed && Math.Max(Math.Abs(at.X - pressed.X), Math.Abs(at.Y - pressed.Y)) >= DragFrom;

            if (!this.thisDragging)
            {
                return;
            }

            double x = at.X;
            double divisions = (x - this.thisLastDragX) / Math.Max(1, grid.Width / across);
            this.thisLastDragX = x;
            if (divisions != 0)
            {
                this.Panned?.Invoke(this, divisions);
            }
        }

        protected override void OnPointerReleased(Avalonia.Input.PointerReleasedEventArgs e)
        {
            base.OnPointerReleased(e);

            if (this.thisIsLocked)
            {
                return;
            }

            bool isClick = this.thisPressedAt is not null && !this.thisDragging;
            bool lettingGoOfSelection = this.thisSelectingFrom is not null && !this.thisSelectDragged;
            (int Index, bool Up)? pressed = this.thisControlDragged ? null : this.thisPressedControl;
            this.LetGo();
            e.Pointer.Capture(null);

            if (lettingGoOfSelection)
            {
                this.Selected?.Invoke(null);
            }

            if (pressed is { } control)
            {
                if (Controls[control.Index] is not null)
                {
                    this.TurnControl(control.Index, control.Up ? 1 : -1);
                }
                else if (this.KindAt(e.GetPosition(this)) is int kind)
                {
                    this.TriggerTypePicked?.Invoke(kind);
                }
            }

            this.thisLastWasClick = isClick;

            if (isClick)
            {
                this.Clicked?.Invoke(this, EventArgs.Empty);
            }

            if (!new Rect(this.Bounds.Size).Contains(e.GetPosition(this)))
            {
                this.PointAt(null);
            }
        }

        protected override void OnPointerExited(Avalonia.Input.PointerEventArgs e)
        {
            base.OnPointerExited(e);
            this.PointAtMarker(Marker.None);

            if (this.thisPressedAt is null && this.thisMoving == Marker.None)
            {
                this.PointAt(null);
            }
        }

        protected override void OnPointerCaptureLost(Avalonia.Input.PointerCaptureLostEventArgs e)
        {
            base.OnPointerCaptureLost(e);
            this.LetGo();
        }

        protected override void OnPointerWheelChanged(Avalonia.Input.PointerWheelEventArgs e)
        {
            base.OnPointerWheelChanged(e);

            if (this.thisIsLocked)
            {
                return;
            }

            Rect grid = this.GridNow(out int across);

            if (this.ControlAt(e.GetPosition(this)) is { } control)
            {
                e.Handled = true;
                this.TurnControl(control.Index, DialTurns.Take(ref this.thisControlWheel, e.Delta.Y, DialTurns.WheelPerStep));
                return;
            }

            if (this.thisMoving == Marker.None && this.MarkerAt(e.GetPosition(this)) is var marker && marker != Marker.None)
            {
                e.Handled = true;
                this.StepMarker(marker, DialTurns.Take(ref this.thisMarkerWheel, e.Delta.Y, DialTurns.WheelPerStep));
                this.LetGo();
                return;
            }

            // Live, the oscilloscope's time per division: more than 0 longer.
            if (!this.thisCanMove)
            {
                if (this.LiveChannel is not null && grid.Width > 0 && e.Delta.Y != 0)
                {
                    e.Handled = true;
                    this.TurnControl(TimeDivControl, DialTurns.Take(ref this.thisZoomWheel, -e.Delta.Y, DialTurns.WheelPerStep));
                }

                return;
            }

            e.Handled = true;

            if (grid.Width > 0 && e.Delta.Y != 0)
            {
                Point at = e.GetPosition(this);
                this.PointAt(at);

                if (DialTurns.Take(ref this.thisZoomWheel, -e.Delta.Y, DialTurns.WheelPerStep) is var steps && steps != 0)
                {
                    this.Zoomed?.Invoke(this, new ScopeZoom(steps, Math.Clamp((at.X - grid.Center.X) / (grid.Width / across), -across / 2.0, across / 2.0)));
                }
            }
        }

        // A control turned: more than 0 up - "Trigger type" to the next kind, round from the last to the first.
        private void TurnControl(int index, int steps)
        {
            if (steps == 0)
            {
                return;
            }

            if (Controls[index] is { } control)
            {
                this.ControlTurned?.Invoke(steps > 0 ? control.Up : control.Down, Math.Abs(steps));
                return;
            }

            int count = VirtualScopeWording.TriggerTypes.Length;
            int now = Array.IndexOf(VirtualScopeWording.TriggerTypes, this.thisControlValues.ElementAtOrDefault(index));
            this.TriggerTypePicked?.Invoke(now < 0 ? (steps > 0 ? 0 : count - 1) : ((now + steps) % count + count) % count);
        }

        // Where "Trigger type"'s kinds stand - none with no controls.
        private IReadOnlyList<Rect> KindsNow()
        {
            ScopePanelLayout layout = this.PanelNow();
            return layout.Controls.Count > VirtualScopeWording.TriggerTypeControl
                ? ScopePanelGeometry.KindsIn(layout.Controls[VirtualScopeWording.TriggerTypeControl], layout.IsTwoLines, this.Unit)
                : [];
        }

        // The kind of trigger at a place - null for none.
        private int? KindAt(Point at)
        {
            IReadOnlyList<Rect> kinds = this.KindsNow();

            for (int i = 0; i < kinds.Count; i++)
            {
                if (kinds[i].Inflate(2).Contains(at))
                {
                    return i;
                }
            }

            return null;
        }

        // The control at a place, and whether its upper half is.
        private (int Index, bool Up)? ControlAt(Point at)
        {
            IReadOnlyList<Rect> controls = this.PanelNow().Controls;

            for (int i = 0; i < controls.Count; i++)
            {
                if (controls[i].Contains(at))
                {
                    return (i, at.Y < controls[i].Center.Y);
                }
            }

            return null;
        }

        // The divisions of what is shown, across and down.
        private int AcrossNow() =>
            this.thisFrame is not { Channels: [{ } first, ..] } frame
                ? this.thisDeep?.ScreenDivisions ?? EmptyAcross
                : VirtualScopeGeometry.HorizontalDivisions(first.Volts.Length, first.Settings.Preamble.XIncrement, frame.Settings.SecondsPerDivision);

        private int Down => this.thisDeep?.DivisionsDown ?? this.thisFrame?.Settings.DivisionsDown ?? VirtualScopeGeometry.VerticalDivisions;

        // The time in the middle of the screen from the trigger - 0, the screen's middle itself, live - and the time per division of what is
        // shown; null with nothing.
        private (double Middle, double PerDivision)? TimeBase() =>
            this.thisDeep is not null && this.thisView is { } view ? (view.TimeOffset, view.SecondsPerDivision)
            : this.thisFrame is { Settings.SecondsPerDivision: > 0 } frame ? (0, frame.Settings.SecondsPerDivision)
            : null;

        // The moment at `x` on the screen, from the trigger - at the grid's edge beside it.
        private double? SecondsAt(double x, Rect grid, int across) =>
            this.TimeBase() is { } time && grid.Width > 0
                ? time.Middle + (Math.Clamp(x, grid.Left, grid.Right) - grid.Center.X) / (grid.Width / across) * time.PerDivision
                : null;

        // Where the selection is drawn, cut to the grid, and whether its own ends are on it - null for none, or one off the screen.
        private (Rect Band, bool StartsOnIt, bool EndsOnIt)? SelectionBand(Rect grid, int across)
        {
            if (this.thisSelection is not { } selected || this.TimeBase() is not { } time || grid.Width <= 0)
            {
                return null;
            }

            double perSecond = grid.Width / across / time.PerDivision;
            double left = grid.Center.X + (selected.From - time.Middle) * perSecond;
            double right = grid.Center.X + (selected.To - time.Middle) * perSecond;

            return right < grid.Left || left > grid.Right
                ? null
                : (new Rect(new Point(Math.Max(left, grid.Left), grid.Top), new Point(Math.Min(right, grid.Right), grid.Bottom)), left >= grid.Left, right <= grid.Right);
        }

        // The selection's band under the trace: a tint of its color.
        private void DrawSelection(DrawingContext context, Rect grid, int across, Palette palette)
        {
            if (this.SelectionBand(grid, across) is { } shown)
            {
                context.FillRectangle(palette.SelectionFill, shown.Band);
            }
        }

        // ###########################################################################################
        // Over the trace: the time outside the selection darkened - so it stands out however thick the trace is - its ends in its color, and
        // its span at the foot of its band, inside the grid (at its top, the crosshair's box stands).
        // ###########################################################################################
        private void DrawSelectionOver(DrawingContext context, Rect grid, int across, Palette palette)
        {
            if (this.thisSelection is not { } selected || this.TimeBase() is not { } time)
            {
                return;
            }

            if (this.SelectionBand(grid, across) is not { } shown)
            {
                context.FillRectangle(palette.SelectionShade, grid);
                return;
            }

            context.FillRectangle(palette.SelectionShade, new Rect(grid.TopLeft, new Point(shown.Band.Left, grid.Bottom)));
            context.FillRectangle(palette.SelectionShade, new Rect(new Point(shown.Band.Right, grid.Top), grid.BottomRight));

            double scaling = TopLevel.GetTopLevel(this)?.RenderScaling ?? 1;
            var pen = new Pen(palette.Selection, 1 / scaling);

            if (shown.StartsOnIt)
            {
                double x = VirtualScopeGeometry.OnPixel(shown.Band.Left, scaling);
                context.DrawLine(pen, new Point(x, grid.Top), new Point(x, grid.Bottom));
            }

            if (shown.EndsOnIt)
            {
                double x = VirtualScopeGeometry.OnPixel(shown.Band.Right, scaling);
                context.DrawLine(pen, new Point(x, grid.Top), new Point(x, grid.Bottom));
            }

            FormattedText text = this.TagText(VirtualScopeWording.MomentText(selected.Seconds, time.PerDivision), palette);
            double half = text.Width / 2 + 5 * this.Unit;
            double middle = grid.Width > 2 * half ? Math.Clamp(shown.Band.Center.X, grid.Left + half, grid.Right - half) : grid.Center.X;
            var tag = new Rect(middle - half, grid.Bottom - 4 * this.Unit - text.Height - 4, 2 * half, text.Height + 4);
            context.DrawRectangle(palette.Selection, null, tag, 3, 3);
            context.DrawText(text, new Point(middle - text.Width / 2, tag.Top + 2));
        }

        // The room round the grid: for the 0 V marker on the left, the trigger level's on the right and its moment on top.
        private Thickness Markings => new(42 * this.Unit, 22 * this.Unit, 50 * this.Unit, 22 * this.Unit);

        // "Trigger type" the wider control, for the word of the kind picked beside its kinds.
        private ScopePanelLayout PanelNow() =>
            ScopePanelGeometry.Of(
                this.Bounds.Size, this.Unit, this.thisControlValues.Count, this.thisReadings.Count,
                this.thisControlValues.Count > VirtualScopeWording.TriggerTypeControl ? VirtualScopeWording.TriggerTypeControl : -1);

        // Where the grid stands, and its divisions across - between its controls and its readings.
        private Rect GridNow(out int across)
        {
            across = this.AcrossNow();

            return VirtualScopeGeometry.GridIn(
                new Rect(this.Bounds.Size).Deflate(this.PanelNow().Room).Deflate(this.Markings), across, this.Down);
        }

        // The values along the axes of what is shown - the times first.
        internal (IReadOnlyList<ScopeAxisLabel> Times, IReadOnlyList<ScopeAxisLabel> Volts) AxesNow()
        {
            _ = this.GridNow(out int across);

            return this.thisDeep is { } deep && this.thisView is { } view
                    ? (ScopeAxes.Times(view.SecondsPerDivision, across, view.TimeOffset), ScopeAxes.Volts(view.OffsetFor(deep.Channel), view.VoltsPerDivision, this.Down))
                : this.thisFrame is { Channels: [{ Settings: { } channel }, ..] } frame
                    ? (ScopeAxes.Times(frame.Settings.SecondsPerDivision, across), ScopeAxes.Volts(channel.Offset, channel.VoltsPerDivision, this.Down))
                : ([], []);
        }

        private const double AxisTextSize = 10;

        // The volt labels' size here - the 0 V flag's words the same (VirtualScopeGeometry.ZeroFlag).
        private double VoltLabelSize => AxisTextSize * this.Unit;

        // Each text's once, at the size they are: drawn 25 times a second, and the same ones again and again.
        private readonly Dictionary<string, FormattedText> thisAxisTexts = new(StringComparer.Ordinal);
        private double thisAxisTextSize;

        private FormattedText AxisText(string text, Palette palette)
        {
            if (Math.Abs(this.thisAxisTextSize - AxisTextSize * this.Unit) > 0.01)
            {
                this.thisAxisTextSize = AxisTextSize * this.Unit;
                this.thisAxisTexts.Clear();
            }

            if (this.thisAxisTexts.TryGetValue(text, out FormattedText? made))
            {
                return made;
            }

            if (this.thisAxisTexts.Count > 400)
            {
                this.thisAxisTexts.Clear();
            }

            return this.thisAxisTexts[text] =
                new FormattedText(text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, Typeface.Default, this.thisAxisTextSize, palette.AxisText);
        }

        // Under the grid its times, left of it its volts - where the 0 V flag does not stand: it says that one, and stands at the edge 0 V is
        // past, off the screen.
        private void DrawAxes(DrawingContext context, Rect grid, Palette palette)
        {
            (IReadOnlyList<ScopeAxisLabel> times, IReadOnlyList<ScopeAxisLabel> volts) = this.AxesNow();
            double widest = times.Select(label => this.AxisText(label.Text, palette).Width).DefaultIfEmpty(0).Max();

            foreach (ScopeAxisLabel label in ScopeAxes.Shown(times, widest + 8, grid.Width / Math.Max(1, times.Count - 1)))
            {
                FormattedText text = this.AxisText(label.Text, palette);
                context.DrawText(text, new Point(grid.Left + label.At * grid.Width - text.Width / 2, grid.Bottom + 6 * this.Unit));
            }

            double flag = this.ZeroY(grid) is double zero ? VirtualScopeView.Inside(zero, grid) : double.NaN;

            foreach (ScopeAxisLabel label in ScopeAxes.Shown(volts, AxisTextSize * this.Unit + 3, grid.Height / Math.Max(1, volts.Count - 1)))
            {
                FormattedText text = this.AxisText(label.Text, palette);
                double y = grid.Top + label.At * grid.Height;

                if (!(Math.Abs(y - flag) < VirtualScopeGeometry.ZeroFlagClear * this.VoltLabelSize))
                {
                    context.DrawText(text, new Point(grid.Left - 5 * this.Unit - text.Width, y - text.Height / 2));
                }
            }
        }

        // What is shown: the live channel, where it has a scale, and the volts of its division - a replay's by its view.
        private VirtualScopeChannelSettings? LiveChannel => this.thisFrame is { Channels: [{ Settings: { VoltsPerDivision: > 0 } channel }, ..] } ? channel : null;

        private double? VoltsPerDivisionNow => this.thisDeep is not null ? this.thisView?.VoltsPerDivision : this.LiveChannel?.VoltsPerDivision;

        // Where 0 V stands, in volts from the middle - live, where its marker is dragged to - null with nothing shown.
        private double? ZeroNow() =>
            this.thisDeep is { } deep && this.thisView is { } view ? view.OffsetFor(deep.Channel)
            : this.LiveChannel is { } channel ? this.thisDraggedZero.Shown(channel.Offset, this.thisClock.Elapsed)
            : null;

        // The trigger's level, where it is the channel's shown - live, where its marker is dragged to.
        private double? LevelNow() =>
            this.thisDeep is { } deep && this.thisView is { } view ? VirtualScopeView.IsTriggerOf(deep.Settings, deep.Channel) ? view.TriggerLevel : null
            : this.LiveChannel is { } channel && this.thisFrame!.Settings is { TriggerLevel: { } level } settings && VirtualScopeView.IsTriggerOf(settings, channel)
                ? this.thisDraggedLevel.Shown(level, this.thisClock.Elapsed)
            : null;

        // Where 0 V stands, null with nothing shown.
        private double? ZeroY(Rect grid) =>
            this.ZeroNow() is double zero && this.VoltsPerDivisionNow is double volts ? VirtualScopeGeometry.YOf(0, zero, volts, grid, this.Down) : null;

        // The trigger level's height - among the trace's volts, so by where the oscilloscope's 0 V is, not where its marker is dragged to.
        private double? LevelY(Rect grid) =>
            this.LevelNow() is double level && this.VoltsPerDivisionNow is double volts &&
            (this.thisDeep is not null ? this.ZeroNow() : this.LiveChannel?.Offset) is double offset
                ? VirtualScopeGeometry.YOf(level, offset, volts, grid, this.Down)
                : null;

        private Marker MarkerAt(Point at) =>
            this.GridNow(out _) is not { Height: > 0 } grid ? Marker.None
            : this.ZeroY(grid) is double zero && VirtualScopeGeometry.ZeroMarker(VirtualScopeView.Inside(zero, grid), grid, this.VoltLabelSize).Contains(at) ? Marker.Zero
            : this.LevelY(grid) is double level &&
              (VirtualScopeGeometry.LevelMarker(VirtualScopeView.Inside(level, grid), grid, this.Unit).Contains(at) ||
               (!this.thisCanMove && VirtualScopeGeometry.LevelLine(VirtualScopeView.Inside(level, grid), grid).Contains(at))) ? Marker.Level
            : Marker.None;

        // A marker off the screen stands at its edge, so it can be taken hold of.
        private static double Inside(double y, Rect grid) => Math.Clamp(y, grid.Top, grid.Bottom);

        private bool IsLevelLinePointed => this.thisMoving == Marker.Level || this.thisPointedMarker == Marker.Level;

        // ###########################################################################################
        // The marker taken hold of dragged to `y`: moved by the steps of its volts that is.
        // ###########################################################################################
        private void MoveMarker(double y, Rect grid)
        {
            if (this.VoltsPerDivisionNow is not double volts || volts <= 0)
            {
                return;
            }

            double step = VirtualScopeView.StepOf(this.thisMoving, volts);
            int steps = DialTurns.Take(
                ref this.thisMarkerCarried, this.thisLastMarkerY - y, grid.Height / this.Down * step / volts);
            this.thisLastMarkerY = y;
            this.StepMarker(this.thisMoving, steps);
        }

        private static double StepOf(Marker marker, double voltsPerDivision) =>
            marker == Marker.Zero ? ZeroPosition.StepAt(voltsPerDivision) : ScopeFormatting.TriggerLevelStepVolts;

        // ###########################################################################################
        // `marker` moved `steps` up, less than 0 down: told - and, live, drawn there at once.
        // ###########################################################################################
        private void StepMarker(Marker marker, int steps)
        {
            if (steps == 0 || this.VoltsPerDivisionNow is not double volts || volts <= 0)
            {
                return;
            }

            bool zero = marker == Marker.Zero;
            double within = VirtualScopeView.StepOf(marker, volts) / 2.5;

            if (this.thisDeep is null && zero && this.ZeroNow() is double offset)
            {
                this.thisDraggedZero.DragTo(ZeroPosition.Moved(offset, volts, steps), within);
            }
            else if (this.thisDeep is null && !zero && this.LevelNow() is double level)
            {
                for (int i = 0; i < Math.Abs(steps); i++)
                {
                    level = ScopeFormatting.GetNextSnappedTriggerLevelVolts(level, Math.Sign(steps));
                }

                this.thisDraggedLevel.DragTo(level, within);
            }

            this.TurnControl(zero ? ZeroControl : TriggerLevelControl, steps);
            this.InvalidateVisual();
        }

        // ###########################################################################################
        // What the crosshair reads: the recording replayed by its view around its trigger - or the live screen as it is set, a trace of its own
        // points (kept while the frame is) - null with neither.
        // ###########################################################################################
        private (DeepTrace Trace, ReplayView View, double Trigger)? Pointable()
        {
            if (this.thisDeep is { } deep && this.thisView is { } view)
            {
                return (deep, view, this.thisDeepTrigger);
            }

            if (this.thisFrame is not { Channels: [{ Settings.VoltsPerDivision: > 0 } channel, ..] } frame || channel.Codes.Length < 2)
            {
                return null;
            }

            if (!ReferenceEquals(this.thisLiveTraceOf, frame) || this.thisLiveTrace?.ScreenDivisions != this.AcrossNow())
            {
                this.thisLiveTrace = DeepTrace.OfLive(frame, channel, this.AcrossNow());
                this.thisLiveTraceOf = frame;
            }

            VirtualScopeSettings settings = frame.Settings;
            return (this.thisLiveTrace, new ReplayView(settings.SecondsPerDivision, channel.Settings.VoltsPerDivision, settings.TriggerLevel, settings.TriggerSlope), 0);
        }

        private DeepTrace? thisLiveTrace;
        private VirtualScopeFrame? thisLiveTraceOf;

        // What is read where the pointer is, its line at `x` - null with nothing shown, or the pointer beside the grid.
        private ReplayCursor? CursorIn(Rect grid, out double x)
        {
            x = this.thisPointer?.X ?? double.NaN;

            if (this.Pointable() is not { } shown || grid.Width <= 0 || !(x >= grid.Left && x <= grid.Right))
            {
                return null;
            }

            ReplayCursor cursor = ReplayCursor.At(shown.Trace, shown.View, shown.Trigger, (x - grid.Left) / grid.Width, grid.Width);
            x = grid.Left + cursor.Across * grid.Width;
            return cursor;
        }

        // The volts of the pointer's height, its line at `y` - null with no line down, or the pointer over or under the grid.
        private string? LevelIn(Rect grid, out double y)
        {
            y = this.thisPointer?.Y ?? double.NaN;

            if (this.CursorIn(grid, out _) is null || !(y >= grid.Top && y <= grid.Bottom) || this.Pointable() is not { } shown)
            {
                return null;
            }

            ReplayView view = shown.View;
            double offset = view.OffsetFor(shown.Trace.Channel);
            double volts = ScopeSnap.To(
                VirtualScopeGeometry.VoltsAt(y, offset, view.VoltsPerDivision, grid, this.Down), ScopeSnap.VoltsStep(view.VoltsPerDivision));
            y = Math.Clamp(VirtualScopeGeometry.YOf(volts, offset, view.VoltsPerDivision, grid, this.Down), grid.Top, grid.Bottom);
            return ScopeSnap.VoltsText(volts, view.VoltsPerDivision);
        }

        public override void Render(DrawingContext context)
        {
            Palette palette = Palette.Screen;
            var bounds = new Rect(this.Bounds.Size);
            context.FillRectangle(palette.Background, bounds, 6);

            VirtualScopeFrame? frame = this.thisFrame;
            Rect grid = this.GridNow(out int across);
            if (grid.Width <= 0 || grid.Height <= 0)
            {
                return;
            }

            this.DrawGrid(context, grid, across, this.Down, this.ZeroY(grid), palette);
            this.DrawAxes(context, grid, palette);
            this.DrawPanel(context, palette);
            this.DrawSelection(context, grid, across, palette);
            this.DrawLevelLine(context, grid, palette);
            if (this.thisDeep is { } deep && this.thisView is { } deepView)
            {
                double momentX = this.MomentX(grid, across) ?? grid.Center.X;
                this.DrawMomentLine(context, momentX, grid, palette);
                this.DrawDeepLine(context, deep, deepView, this.thisDeepTrigger, grid, across, palette);
                this.DrawMarkers(context, deepView.TriggerSlope, deepView.Pulse, momentX, grid, palette);
                this.DrawSelectionOver(context, grid, across, palette);

                if (this.CursorIn(grid, out double x) is { } cursor)
                {
                    this.DrawCursor(context, cursor, x, deep, deepView, grid, palette);
                }

                return;
            }

            if (frame == null)
            {
                return;
            }

            VirtualScopeSettings settings = frame.Settings;
            double liveMomentX = this.MomentX(grid, across) ?? grid.Center.X;
            this.DrawMomentLine(context, liveMomentX, grid, palette);

            foreach (VirtualScopeChannel channel in frame.Channels)
            {
                this.DrawTrace(context, channel, settings, grid, across, palette);
            }

            this.DrawMarkers(context, settings.TriggerSlope, settings.Pulse, liveMomentX, grid, palette);
            this.DrawSelectionOver(context, grid, across, palette);

            if (this.CursorIn(grid, out double pointedX) is { } live && this.Pointable() is { } shown)
            {
                this.DrawCursor(context, live, pointedX, shown.Trace, shown.View, grid, palette);
            }
        }

        // The controls and the readings, each in a cell of its own: its name beside its value, or over it.
        private void DrawPanel(DrawingContext context, Palette palette)
        {
            ScopePanelLayout layout = this.PanelNow();

            // Locked, its controls greyed out - nothing on them turns (IsLocked).
            if (this.thisIsLocked)
            {
                using (context.PushOpacity(LockedControlsOpacity))
                {
                    this.DrawControls(context, layout, palette);
                }
            }
            else
            {
                this.DrawControls(context, layout, palette);
            }

            for (int i = 0; i < layout.Readings.Count; i++)
            {
                Rect place = layout.Readings[i];
                context.DrawRectangle(
                    palette.Control, this.thisSelection is null ? palette.ControlPen : palette.SelectionPen, place, CellRadius * this.Unit, CellRadius * this.Unit);
                double inset = (layout.IsTwoLines ? 6 : 9) * this.Unit;
                this.DrawNamed(
                    context, this.thisReadings[i].Name, this.thisReadings[i].Value, palette.Trace,
                    new Rect(place.X + inset, place.Y, Math.Max(0, place.Width - inset - (layout.IsTwoLines ? 2 * this.Unit : inset)), place.Height),
                    layout.IsTwoLines, palette);
            }
        }

        private void DrawControls(DrawingContext context, ScopePanelLayout layout, Palette palette)
        {
            for (int i = 0; i < layout.Controls.Count; i++)
            {
                Rect place = layout.Controls[i];
                (int Index, bool Up)? pointed = this.thisPressedControl ?? this.thisPointedControl;
                bool isPointed = pointed?.Index == i;
                IBrush ink = i == TimeDivControl ? palette.CursorText : i is TriggerLevelControl or VirtualScopeWording.TriggerTypeControl ? palette.Trigger : palette.Trace;
                double radius = CellRadius * this.Unit;

                if (Controls[i] is null)
                {
                    this.DrawKinds(context, place, layout.IsTwoLines, isPointed, palette);
                    continue;
                }

                context.DrawRectangle(palette.Control, isPointed ? new Pen(ink, 1) : palette.ControlPen, place, radius, radius);

                if (isPointed)
                {
                    using (context.PushClip(new RoundedRect(place.Deflate(1), radius)))
                    {
                        context.FillRectangle(
                            palette.ControlPointed,
                            pointed!.Value.Up ? place.WithHeight(place.Height / 2) : new Rect(place.X, place.Center.Y, place.Width, place.Height / 2));
                    }
                }

                // A control too narrow for both keeps its value: its halves are pressed all the same. A locked one has none.
                bool hasArrows = !this.thisIsLocked && place.Width >= 84 * this.Unit;

                if (hasArrows)
                {
                    double arrow = 4.5 * this.Unit;
                    var middle = new Point(place.Right - 12 * this.Unit, place.Center.Y);
                    double from = Math.Max(3 * this.Unit, place.Height * 0.14);
                    VirtualScopeView.Triangle(
                        context, isPointed && pointed!.Value.Up ? ink : palette.AxisText,
                        middle + new Point(-arrow, -from), middle + new Point(arrow, -from), middle + new Point(0, -from - arrow * 1.2));
                    VirtualScopeView.Triangle(
                        context, isPointed && !pointed!.Value.Up ? ink : palette.AxisText,
                        middle + new Point(-arrow, from), middle + new Point(arrow, from), middle + new Point(0, from + arrow * 1.2));
                }

                double inset = (hasArrows ? 8 : 5) * this.Unit;
                this.DrawNamed(
                    context, VirtualScopeWording.ControlNames[i], this.thisControlValues[i], ink,
                    new Rect(place.X + inset, place.Y, Math.Max(0, place.Width - inset - (hasArrows ? 25 : 2) * this.Unit), place.Height),
                    layout.IsTwoLines, palette);
            }
        }

        private const double CellRadius = 5;

        // ###########################################################################################
        // "Trigger type": its name, the word for the kind triggered on - "Rising", "Falling", "Pulse", "-" for another - bold in the trigger's
        // color, as every control says its value (owner request, 2026-12-04: "how can we also show the text for it, so it is clear? ... so it
        // is always visible"), and each kind of trigger as an oscilloscope draws it, the one triggered on framed in the trigger's color and the
        // one under the pointer lit ("the 3 trigger types should be moved to there"). Where they stand, ScopePanelGeometry.TextsIn.
        // ###########################################################################################
        private void DrawKinds(DrawingContext context, Rect place, bool isTwoLines, bool isPointed, Palette palette)
        {
            double radius = CellRadius * this.Unit;
            context.DrawRectangle(palette.Control, isPointed ? new Pen(palette.Trigger, 1) : palette.ControlPen, place, radius, radius);

            IReadOnlyList<Rect> kinds = ScopePanelGeometry.KindsIn(place, isTwoLines, this.Unit);
            string nameText = VirtualScopeWording.ControlNames[VirtualScopeWording.TriggerTypeControl];
            string wordText = this.thisControlValues.ElementAtOrDefault(VirtualScopeWording.TriggerTypeControl) ?? "-";
            FormattedText name = this.AxisText(nameText, palette);
            FormattedText word = VirtualScopeView.BoxText(wordText, 13 * this.Unit, palette.Trigger, bold: true);
            TriggerTypeTexts texts = ScopePanelGeometry.TextsIn(place, isTwoLines, this.Unit, name.Width, name.Height, word.Width, word.Height);

            if (texts.Scale < 1)
            {
                name = VirtualScopeView.BoxText(nameText, this.thisAxisTextSize * texts.Scale, palette.AxisText, bold: false);
                word = VirtualScopeView.BoxText(wordText, 13 * this.Unit * texts.Scale, palette.Trigger, bold: true);
            }

            using (context.PushClip(texts.Name))
            {
                context.DrawText(name, texts.Name.TopLeft);
            }

            using (context.PushClip(texts.Word))
            {
                context.DrawText(word, texts.Word.TopLeft);
            }

            int picked = Array.IndexOf(VirtualScopeWording.TriggerTypes, this.thisControlValues.ElementAtOrDefault(VirtualScopeWording.TriggerTypeControl));
            int? under = isPointed && this.thisPointer is { } pointer ? this.KindAt(pointer) : null;

            for (int i = 0; i < kinds.Count; i++)
            {
                Rect kind = kinds[i];

                if (i == picked || i == under)
                {
                    context.DrawRectangle(
                        i == under ? palette.ControlPointed : null, i == picked ? new Pen(palette.Trigger, 1.2) : null, kind.Deflate(0.5), 3 * this.Unit, 3 * this.Unit);
                }

                double size = Math.Min(kind.Width - 6 * this.Unit, kind.Height - 4 * this.Unit) / 14;
                Point[] figure = VirtualScopeGeometry.TriggerSlope(
                    i == 1 ? TriggerEdges.Falling : TriggerEdges.Rising,
                    new Point(kind.Center.X - 7 * size, kind.Center.Y - 5 * size),
                    size,
                    i == 2 ? new PulseTrigger(true, false, 1) : null);
                var pen = new Pen(i == picked ? palette.Trigger : palette.AxisText, Math.Max(1, 1.6 * size));

                for (int j = 1; j < figure.Length; j++)
                {
                    context.DrawLine(pen, figure[j - 1], figure[j]);
                }
            }
        }

        private void DrawNamed(DrawingContext context, string name, string value, IBrush ink, Rect place, bool isTwoLines, Palette palette)
        {
            FormattedText label = this.AxisText(name, palette);

            // A name with no room for all of it is a little smaller.
            if (label.Width > place.Width && place.Width > 0)
            {
                label = VirtualScopeView.BoxText(name, this.thisAxisTextSize * Math.Max(0.75, place.Width / label.Width), palette.AxisText, bold: false);
            }

            var bold = new Typeface(FontFamily.Default, FontStyle.Normal, FontWeight.Bold);
            var text = new FormattedText(value, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, bold, 13 * this.Unit, ink);

            // So is a value, over its name: a narrow screen's six readings.
            if (isTwoLines && text.Width > place.Width && place.Width > 0)
            {
                text = new FormattedText(
                    value, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, bold, 13 * this.Unit * Math.Max(0.75, place.Width / text.Width), ink);
            }

            using (context.PushClip(place))
            {
                double top = place.Center.Y - (label.Height + text.Height) / 2;
                context.DrawText(label, isTwoLines ? new Point(place.X, top) : new Point(place.X, place.Center.Y - label.Height / 2));
                context.DrawText(
                    text, isTwoLines ? new Point(place.X, top + label.Height) : new Point(Math.Max(place.X + label.Width + 4, place.Right - text.Width), place.Center.Y - text.Height / 2));
            }
        }

        // The 0 V flag, the trigger level's marker, and the trigger's moment at `momentX`.
        private void DrawMarkers(DrawingContext context, string slope, PulseTrigger? pulse, double momentX, Rect grid, Palette palette)
        {
            if (this.ZeroY(grid) is double zero)
            {
                this.DrawZeroFlag(context, VirtualScopeView.Inside(zero, grid), VirtualScopeGeometry.OffScreen(zero, grid), grid, palette);
            }

            if (this.LevelNow() is double level && this.LevelY(grid) is double levelY)
            {
                VirtualScopeView.DrawTriggerLevel(context, level, VirtualScopeView.Inside(levelY, grid), grid, this.Unit, palette);
            }

            VirtualScopeView.DrawTriggerMoment(context, momentX, slope, pulse, grid, this.Unit, palette);
        }

        // The trigger level's dashed line across the grid, under the trace - a pixel of the screen, discreet but where pointed at. None where the
        // level is off the screen: its marker at the edge says so.
        private void DrawLevelLine(DrawingContext context, Rect grid, Palette palette)
        {
            if (this.LevelY(grid) is not double levelY || levelY < grid.Top || levelY > grid.Bottom)
            {
                return;
            }

            double scaling = TopLevel.GetTopLevel(this)?.RenderScaling ?? 1;
            double y = VirtualScopeGeometry.OnPixel(levelY, scaling);
            var pen = new Pen(this.IsLevelLinePointed ? palette.Trigger : palette.LevelLine, 1 / scaling, palette.LevelDashes);
            context.DrawLine(pen, new Point(grid.Left, y), new Point(grid.Right, y));
        }

        // ###########################################################################################
        // The trigger's moment as a dashed line down the grid, under the trace, as its level's is across it (owner request, 2026-12-04: "Like
        // there is the dashed line for the vertical trigger level, then have the same for the horizontal trigger") - in the same discreet color,
        // as it cannot be taken hold of. None where the moment is off the screen: its marker at the edge says so.
        // ###########################################################################################
        private void DrawMomentLine(DrawingContext context, double momentX, Rect grid, Palette palette)
        {
            if (momentX < grid.Left || momentX > grid.Right)
            {
                return;
            }

            double scaling = TopLevel.GetTopLevel(this)?.RenderScaling ?? 1;
            double x = VirtualScopeGeometry.OnPixel(momentX, scaling);
            context.DrawLine(new Pen(palette.LevelLine, 1 / scaling, palette.LevelDashes), new Point(x, grid.Top), new Point(x, grid.Bottom));
        }

        // The trigger's moment across the grid - a replay's, else the live screen's - null with neither.
        private double? MomentX(Rect grid, int across) =>
            this.thisDeep is not null && this.thisView is { } view ? VirtualScopeGeometry.XOf(0, view.TimeOffset, view.SecondsPerDivision, grid, across)
            : this.thisFrame?.Settings is { } settings ? VirtualScopeGeometry.XOf(0, settings.TimeOffset, settings.SecondsPerDivision, grid, across)
            : null;

        // The trigger level's marker, and the level beside it (owner request, 2026-12-02).
        private static void DrawTriggerLevel(DrawingContext context, double level, double y, Rect grid, double unit, Palette palette)
        {
            VirtualScopeView.Triangle(
                context, palette.Trigger, new Point(grid.Right + 2, y), new Point(grid.Right + 13 * unit, y - 7 * unit), new Point(grid.Right + 13 * unit, y + 7 * unit));

            if (BaselineSettingWords.TriggerLevel(level) is { } words)
            {
                var text = new FormattedText(
                    words, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, Typeface.Default, (AxisTextSize + 1) * unit, palette.Trigger);
                context.DrawText(text, new Point(grid.Right + 16 * unit, y - text.Height / 2));
            }
        }

        // The trigger's moment, and which way it triggers (owner request, 2026-12-02: "show the trigger style for the horizontal trigger").
        // Off the screen, a marker at the edge it is past points to it.
        private static void DrawTriggerMoment(DrawingContext context, double triggerX, string slope, PulseTrigger? pulse, Rect grid, double unit, Palette palette)
        {
            if (triggerX >= grid.Left && triggerX <= grid.Right)
            {
                Point[] edge = VirtualScopeGeometry.TriggerSlope(slope, new Point(triggerX + 12 * unit, grid.Top - 14 * unit), unit, pulse);

                for (int i = 1; i < edge.Length; i++)
                {
                    context.DrawLine(palette.SlopePen, edge[i - 1], edge[i]);
                }
            }

            Point[] marker = VirtualScopeGeometry.TriggerMoment(triggerX, grid, unit);
            VirtualScopeView.Triangle(context, palette.Trigger, marker[0], marker[1], marker[2]);
        }

        // ###########################################################################################
        // A deep capture's trace by its view, around the trigger at `trigger` seconds - the middle of the screen its TimeOffset from it: every column of the grid the least to
        // the most of the points in it, or - two points a column or fewer - the points themselves.
        // ###########################################################################################
        private void DrawDeepLine(DrawingContext context, DeepTrace deep, ReplayView view, double trigger, Rect grid, int across, Palette palette)
        {
            double offset = view.OffsetFor(deep.Channel);
            double voltsPerDivision = view.VoltsPerDivision;
            double secondsPerPixel = view.SecondsPerDivision * across / grid.Width;
            double middle = trigger + view.TimeOffset;
            double leftSeconds = middle - view.SecondsPerDivision * across / 2;
            double Y(byte code) => Math.Clamp(VirtualScopeGeometry.YOf(deep.VoltsOf(code), offset, voltsPerDivision, grid, deep.DivisionsDown), grid.Top, grid.Bottom);

            List<Point> line = this.thisLine;
            line.Clear();

            if (secondsPerPixel / deep.Preamble.XIncrement <= ReplayCursor.MostPointsDrawn)
            {
                long first = Math.Max(0, deep.IndexAt(leftSeconds) - 1);
                long last = Math.Min(deep.Count - 1, deep.IndexAt(leftSeconds + secondsPerPixel * grid.Width) + 1);

                for (long i = first; i <= last; i++)
                {
                    line.Add(new Point(VirtualScopeGeometry.XOf(deep.SecondsAt(i), middle, view.SecondsPerDivision, grid, across), Y(deep.Codes[i])));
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
                        line.Add(new Point(double.NaN, 0));
                        continue;
                    }

                    double x = grid.Left + column + 0.5;
                    line.Add(new Point(x, Y(most)));
                    line.Add(new Point(x, Y(least)));
                }
            }

            this.DrawLine(context, line, grid, palette);
        }

        // ###########################################################################################
        // The trace's line over its halo: the halo a small picture of its own, worked out this much coarser than the screen (TraceGlow).
        // ###########################################################################################
        private void DrawLine(DrawingContext context, IReadOnlyList<Point> line, Rect grid, Palette palette)
        {
            using DrawingContext.PushedState clip = context.PushClip(grid);
            double size = Math.Clamp(grid.Width / TraceGlow.GraphWidth, 0.3, 1.5);
            double cell = Math.Clamp(Math.Round(3 * size), 1, 4);
            var pixels = new PixelSize((int)Math.Ceiling(grid.Width / cell), (int)Math.Ceiling(grid.Height / cell));

            if (pixels.Width > 1 && pixels.Height > 1)
            {
                this.thisGlowLine.Clear();

                foreach (Point point in line)
                {
                    this.thisGlowLine.Add(new Point((point.X - grid.Left) / cell, (point.Y - grid.Top) / cell));
                }

                this.DrawGlow(
                    context,
                    this.thisGlow.Of(TraceGlow.SpansOf(this.thisGlowLine, pixels.Width, pixels.Height), pixels.Height, 1, size / cell),
                    pixels,
                    new Rect(grid.Left, grid.Top, pixels.Width * cell, pixels.Height * cell));
            }

            var geometry = new StreamGeometry();

            using (StreamGeometryContext figure = geometry.Open())
            {
                bool open = false;

                foreach (Point point in line)
                {
                    if (double.IsNaN(point.X))
                    {
                        if (open)
                        {
                            figure.EndFigure(false);
                            open = false;
                        }
                    }
                    else if (open)
                    {
                        figure.LineTo(point);
                    }
                    else
                    {
                        figure.BeginFigure(point, false);
                        open = true;
                    }
                }

                if (open)
                {
                    figure.EndFigure(false);
                }
            }

            context.DrawGeometry(null, palette.TracePen, geometry);
        }

        // The trace's color, so much of it a pixel, written into a picture kept from frame to frame - another size is another picture, the one
        // before still drawn by the render thread for a moment.
        private void DrawGlow(DrawingContext context, ReadOnlySpan<float> glow, PixelSize pixels, Rect place)
        {
            if (this.thisGlowPicture?.PixelSize != pixels)
            {
                this.thisGlowPicture = new WriteableBitmap(pixels, new Vector(96, 96), PixelFormat.Bgra8888, AlphaFormat.Premul);
                this.thisGlowPixels = new int[pixels.Width * pixels.Height];
            }

            for (int i = 0; i < glow.Length; i++)
            {
                this.thisGlowPixels[i] = VirtualScopeView.GlowColor[(int)(glow[i] * 255 + 0.5f)];
            }

            using (ILockedFramebuffer locked = this.thisGlowPicture.Lock())
            {
                for (int row = 0; row < pixels.Height; row++)
                {
                    Marshal.Copy(this.thisGlowPixels, row * pixels.Width, locked.Address + row * locked.RowBytes, pixels.Width);
                }
            }

            using (context.PushRenderOptions(new RenderOptions { BitmapInterpolationMode = BitmapInterpolationMode.LowQuality }))
            {
                context.DrawImage(this.thisGlowPicture, new Rect(0, 0, pixels.Width, pixels.Height), place);
            }
        }

        private readonly List<Point> thisLine = [];
        private readonly List<Point> thisGlowLine = [];
        private readonly TraceGlow thisGlow = new();
        private WriteableBitmap? thisGlowPicture;
        private int[] thisGlowPixels = [];

        // The trace's color at each of 256 opacities, as a picture holds it: its color times its opacity.
        private static readonly int[] GlowColor = Enumerable.Range(0, 256)
            .Select(alpha =>
            {
                uint color = ScopeScreenColors.Channel1;
                uint Part(int shift) => ((color >> shift) & 0xFF) * (uint)alpha / 255 << shift;
                return unchecked((int)(((uint)alpha << 24) | Part(16) | Part(8) | Part(0)));
            })
            .ToArray();

        // The lines where the pointer is, a pixel each in a dark casing: the one down with its moment under the axis, a ring where it meets the trace
        // - two where that runs from its least to its most - and the box of what it measures there; the one across with its volts on the axis.
        private void DrawCursor(DrawingContext context, ReplayCursor cursor, double pointedX, DeepTrace deep, ReplayView view, Rect grid, Palette palette)
        {
            double scaling = TopLevel.GetTopLevel(this)?.RenderScaling ?? 1;
            var line = new Pen(palette.Cursor, 1 / scaling);
            var casing = new Pen(palette.CursorCasing, 3 / scaling);
            double x = VirtualScopeGeometry.OnPixel(pointedX, scaling);
            bool hasLevel = this.LevelIn(grid, out double pointedY) is not null;
            double y = VirtualScopeGeometry.OnPixel(pointedY, scaling);

            foreach (Pen pen in new[] { casing, line })
            {
                context.DrawLine(pen, new Point(x, grid.Top), new Point(x, grid.Bottom));

                if (hasLevel)
                {
                    context.DrawLine(pen, new Point(grid.Left, y), new Point(grid.Right, y));
                }
            }

            if (this.LevelIn(grid, out _) is { } level)
            {
                FormattedText volts = this.TagText(level, palette);
                this.DrawTag(context, volts, new Point(grid.Left - volts.Width / 2 - 4 * this.Unit, y), palette);
            }

            IReadOnlyList<(string Name, string Value)> lines = VirtualScopeWording.CursorLines(cursor, view.SecondsPerDivision);
            FormattedText moment = this.TagText(lines[0].Value, palette);
            this.DrawTag(context, moment, new Point(x, grid.Bottom + moment.Height / 2 + 4 * this.Unit), palette);

            foreach (double volts in new[] { cursor.Least, cursor.Most }.OfType<double>().Distinct())
            {
                double at = Math.Clamp(
                    VirtualScopeGeometry.YOf(volts, view.OffsetFor(deep.Channel), view.VoltsPerDivision, grid, this.Down), grid.Top, grid.Bottom);
                context.DrawEllipse(palette.Background, palette.RingPen, new Point(x, at), 4, 4);
            }

            // As wide as it can need, whatever it says: playing, it would change its width 25 times a second.
            double size = Math.Clamp(grid.Width / 28, 10, 12.5 * this.Unit);
            List<FormattedText> names = lines.Select(each => VirtualScopeView.BoxText(each.Name, size, palette.AxisText, bold: false)).ToList();
            List<FormattedText> values = lines.Select(each => VirtualScopeView.BoxText(each.Value, size, palette.CursorText, bold: true)).ToList();
            double nameWidth = names.Max(each => each.Width) + 12 * this.Unit;
            double valueWidth = VirtualScopeWording.WidestCursorValues(view.SecondsPerDivision, deep.ScreenDivisions, view.TimeOffset)
                .Select(each => VirtualScopeView.BoxText(each, size, palette.CursorText, bold: true).Width)
                .Concat(values.Select(each => each.Width))
                .Max();
            double line2 = Math.Ceiling(values.Max(each => each.Height)) + 2;
            this.CursorWidthForTests = Math.Ceiling(nameWidth + valueWidth) + 18 * this.Unit;
            var label = new Size(this.CursorWidthForTests, line2 * lines.Count + 12 * this.Unit);
            Point corner = VirtualScopeGeometry.LabelBeside(x, label, grid);
            context.DrawRectangle(palette.CursorBox, palette.CursorBoxPen, new Rect(corner, label), 5, 5);

            for (int i = 0; i < lines.Count; i++)
            {
                double top = corner.Y + 6 * this.Unit + i * line2;
                context.DrawText(names[i], new Point(corner.X + 9 * this.Unit, top));
                context.DrawText(values[i], new Point(corner.X + label.Width - 9 * this.Unit - values[i].Width, top));
            }
        }

        private static FormattedText BoxText(string text, double size, IBrush brush, bool bold) => new(
            text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
            new Typeface(FontFamily.Default, FontStyle.Normal, bold ? FontWeight.Bold : FontWeight.Normal), size, brush);

        private FormattedText TagText(string text, Palette palette) => new(
            text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
            new Typeface(FontFamily.Default, FontStyle.Normal, FontWeight.Bold), (AxisTextSize + 1) * this.Unit, palette.Background);

        private void DrawTag(DrawingContext context, FormattedText text, Point middle, Palette palette)
        {
            var tag = new Rect(middle.X - text.Width / 2 - 4 * this.Unit, middle.Y - text.Height / 2 - 2, text.Width + 8 * this.Unit, text.Height + 4);
            context.DrawRectangle(palette.Cursor, null, tag, 3, 3);
            context.DrawText(text, new Point(middle.X - text.Width / 2, middle.Y - text.Height / 2));
        }

        // ###########################################################################################
        // The grid: its lines (VirtualScopeGeometry.GridLines), its frame, and two axes with a mark every fifth of a division - the middle
        // down, and 0 V (owner request, 2026-12-02: "the 0V horizontal line ... the one having the many smaller dividers"), the middle across on
        // an empty screen, none with 0 V off it. On the screen's own pixels, every one a pixel: kept till the grid or 0 V moves - it is drawn
        // 25 times a second.
        // ###########################################################################################
        private void DrawGrid(DrawingContext context, Rect grid, int across, int down, double? zeroY, Palette palette)
        {
            double scaling = TopLevel.GetTopLevel(this)?.RenderScaling ?? 1;
            var now = (grid, across, down, zeroY ?? grid.Center.Y, scaling);

            if (this.thisGridDrawn is not { } kept || kept.Of != now)
            {
                this.thisGridDrawn = kept = (now, VirtualScopeView.LinesOf(grid, across, down, scaling), VirtualScopeView.AxesOf(grid, across, down, now.Item4, scaling));
            }

            context.DrawGeometry(palette.Grid, null, kept.Lines);
            context.DrawGeometry(palette.Axis, null, kept.Axes);
        }

        private ((Rect, int, int, double, double) Of, Geometry Lines, Geometry Axes)? thisGridDrawn;

        private static StreamGeometry LinesOf(Rect grid, int across, int down, double scaling)
        {
            var geometry = new StreamGeometry();
            using StreamGeometryContext figure = geometry.Open();
            (double[] xs, double[] ys) = VirtualScopeGeometry.GridLines(grid, across, down);

            foreach (double x in xs)
            {
                VirtualScopeView.Fill(figure, x, grid.Top, 0, grid.Height, scaling);
            }

            foreach (double y in ys)
            {
                VirtualScopeView.Fill(figure, grid.Left, y, grid.Width, 0, scaling);
            }

            return geometry;
        }

        private static StreamGeometry AxesOf(Rect grid, int across, int down, double axis, double scaling)
        {
            const double Mark = 3;
            var geometry = new StreamGeometry();
            using StreamGeometryContext figure = geometry.Open();

            foreach (double x in new[] { grid.Left, grid.Center.X, grid.Right })
            {
                VirtualScopeView.Fill(figure, x, grid.Top, 0, grid.Height, scaling);
            }

            VirtualScopeView.Fill(figure, grid.Left, grid.Top, grid.Width, 0, scaling);
            VirtualScopeView.Fill(figure, grid.Left, grid.Bottom, grid.Width, 0, scaling);

            if (axis >= grid.Top && axis <= grid.Bottom)
            {
                VirtualScopeView.Fill(figure, grid.Left, axis, grid.Width, 0, scaling);

                for (int k = 1; k < across * 5; k++)
                {
                    double top = Math.Max(grid.Top, axis - Mark);
                    VirtualScopeView.Fill(figure, grid.Left + k * grid.Width / across / 5, top, 0, Math.Min(grid.Bottom, axis + Mark) - top, scaling);
                }
            }

            for (int k = 1; k < down * 5; k++)
            {
                VirtualScopeView.Fill(figure, grid.Center.X - Mark, grid.Top + k * grid.Height / down / 5, 2 * Mark, 0, scaling);
            }

            return geometry;
        }

        // A rectangle of whole pixels of the screen, one more than `width` and `height` each way.
        private static void Fill(StreamGeometryContext figure, double x, double y, double width, double height, double scaling)
        {
            double left = Math.Floor(x * scaling) / scaling;
            double top = Math.Floor(y * scaling) / scaling;
            double right = (Math.Floor((x + width) * scaling) + 1) / scaling;
            double bottom = (Math.Floor((y + height) * scaling) + 1) / scaling;

            // All the same way round, or one would cut a hole where it crosses another.
            figure.SetFillRule(FillRule.NonZero);
            figure.BeginFigure(new Point(left, top), true);
            figure.LineTo(new Point(right, top));
            figure.LineTo(new Point(right, bottom));
            figure.LineTo(new Point(left, bottom));
            figure.EndFigure(true);
        }

        // Whether the trigger is this channel's - Rigol's "CHAN1" for channel 1.
        private static bool IsTriggerOf(VirtualScopeSettings settings, VirtualScopeChannelSettings channel) =>
            settings.TriggerSource.EndsWith(channel.Number.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);

        private void DrawTrace(DrawingContext context, VirtualScopeChannel channel, VirtualScopeSettings settings, Rect grid, int across, Palette palette)
        {
            if (channel.Volts.Length < 2)
            {
                return;
            }

            this.thisLine.Clear();

            for (int i = 0; i < channel.Volts.Length; i++)
            {
                double x = VirtualScopeGeometry.XOf(channel.Settings.Preamble.SecondsAt(i), settings.TimeOffset, settings.SecondsPerDivision, grid, across);
                double y = VirtualScopeGeometry.YOf(channel.Volts[i], channel.Settings.Offset, channel.Settings.VoltsPerDivision, grid, this.Down);
                this.thisLine.Add(new Point(x, Math.Clamp(y, grid.Top, grid.Bottom)));
            }

            this.DrawLine(context, this.thisLine, grid, palette);
        }

        // The 0 V flag at `y`, its "0V" the volt labels' size (VirtualScopeGeometry.ZeroFlag) - `offScreen` the way 0 V is off the screen.
        private void DrawZeroFlag(DrawingContext context, double y, int offScreen, Rect grid, Palette palette)
        {
            double size = this.VoltLabelSize;

            foreach (Point[] shape in VirtualScopeGeometry.ZeroFlag(y, grid.Left, size, offScreen))
            {
                var geometry = new StreamGeometry();
                using (StreamGeometryContext figure = geometry.Open())
                {
                    figure.BeginFigure(shape[0], true);

                    foreach (Point corner in shape.Skip(1))
                    {
                        figure.LineTo(corner);
                    }

                    figure.EndFigure(true);
                }

                context.DrawGeometry(palette.Trace, null, geometry);
            }

            Rect place = VirtualScopeGeometry.ZeroFlagLabel(y, grid.Left, size);
            var text = new FormattedText(
                VirtualScopeWording.ZeroFlag, CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
                new Typeface(FontFamily.Default, FontStyle.Normal, FontWeight.Bold), size, palette.Background);
            context.DrawText(text, new Point(place.Center.X - text.Width / 2, place.Center.Y - text.Height / 2));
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

            public IBrush Trace { get; } = new SolidColorBrush(ScopeScreenColors.Channel1);

            public Pen TracePen { get; } = new(new SolidColorBrush(ScopeScreenColors.Channel1), ScopeScreenColors.TraceWidth, lineJoin: PenLineJoin.Round);

            public IBrush Background { get; } = new SolidColorBrush(ScopeScreenColors.Background);

            public IBrush Grid { get; } = new SolidColorBrush(ScopeScreenColors.Grid);

            public IBrush Axis { get; } = new SolidColorBrush(ScopeScreenColors.Axis);

            public IBrush Trigger { get; } = new SolidColorBrush(ScopeScreenColors.Trigger);

            public Pen SlopePen { get; } = new(new SolidColorBrush(ScopeScreenColors.Trigger), 1.6);

            public IBrush LevelLine { get; } = new SolidColorBrush(Color.FromUInt32(ScopeScreenColors.Trigger), ScopeScreenColors.LevelLineShare);

            // In widths of the pen, a pixel of the screen.
            public DashStyle LevelDashes { get; } = new([ScopeScreenColors.LevelLineDash, ScopeScreenColors.LevelLineDash], 0);

            public IBrush AxisText { get; } = new SolidColorBrush(ScopeScreenColors.AxisText);

            public IBrush Cursor { get; } = new SolidColorBrush(ScopeScreenColors.Cursor);

            public IBrush CursorText { get; } = new SolidColorBrush(ScopeScreenColors.CursorText);

            public IBrush CursorCasing { get; } = new SolidColorBrush(ScopeScreenColors.CursorCasing);

            public IBrush CursorBox { get; } = new SolidColorBrush(ScopeScreenColors.CursorBox);

            public Pen CursorBoxPen { get; } = new(new SolidColorBrush(ScopeScreenColors.CursorBoxEdge), 1);

            public Pen RingPen { get; } = new(new SolidColorBrush(ScopeScreenColors.Cursor), 1.6);

            public IBrush Control { get; } = new SolidColorBrush(ScopeScreenColors.Control);

            public Pen ControlPen { get; } = new(new SolidColorBrush(ScopeScreenColors.ControlEdge), 1);

            public IBrush ControlPointed { get; } = new SolidColorBrush(ScopeScreenColors.ControlPointed);

            public IBrush Selection { get; } = new SolidColorBrush(ScopeScreenColors.Selection);

            public IBrush SelectionFill { get; } = new SolidColorBrush(Color.FromUInt32(ScopeScreenColors.Selection), ScopeScreenColors.SelectionShare);

            public IBrush SelectionShade { get; } = new SolidColorBrush(Color.FromUInt32(ScopeScreenColors.Background), ScopeScreenColors.SelectionShadeShare);

            public Pen SelectionPen { get; } = new(new SolidColorBrush(ScopeScreenColors.Selection), 1);
        }
    }
}
