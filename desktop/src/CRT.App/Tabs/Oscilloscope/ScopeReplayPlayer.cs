using System;
using System.Collections.Generic;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace CRT
{
    // ###########################################################################################
    // A RECORDING PLAYED ON AN OSCILLOSCOPE'S SCREEN (VirtualScopeView), or the same on several, as if it were live (DeepReplay): its triggers
    // one after the other, one trace at a time (owner decision, 2026-12-02: no overlay of traces), by a view turned as an oscilloscope
    // is - only to what one can be set to (ReplayView, by the model's steps). "Capture from oscilloscope pin-by-pin" and its run window play
    // a capture by it, an oscilloscope collection one of its own (ScopeReplayPanel).
    //
    // THE WHEEL ZOOMS WHERE THE POINTER IS (owner request, 2026-12-04 - about the trigger in the middle from 2026-12-03 until then): what is
    // under it stays under it, the trigger moving off the middle and off the screen with the rest (ReplayView.TimeOffset); a drag moves
    // the trace, its trigger and its times together, as a stopped oscilloscope's horizontal position (owner question, 2026-12-04: "shouldn't
    // it then update the timing in the graph, as I am moving the entire graph?" - it moved to the trigger nearest where it was let go of
    // until then). A double-click puts the trigger in the middle again, all else as it is (CenterOnTrigger). IT PLAYS ON UNDER THE MOUSE, zoomed too (owner decisions,
    // 2026-12-02) - a CLICK pauses it or plays it on; held while it is dragged. Zoomed, the frames are others: the trace on the screen is
    // held - its moment kept - until the next frame plays on from there, and while it is paused.
    //
    // A PART OF ITS TIME SELECTED WITH SHIFT AND A DRAG (Selection, ScopeSelection; owner request, 2026-12-04) is this player's for every
    // screen it plays on, the live screen's too: shown on each, and the readings under the graph are of it alone - its own frequency and duty
    // cycle, not the recording's. A click with SHIFT lets go of it.
    //
    // WHAT IS PICTURED (Picture) is the view on the screen, of the trace paused on or the one the mouse zoomed or dragged it on: it plays on
    // while the pointer is on its way to a button.
    // ###########################################################################################
    internal sealed class ScopeReplayPlayer
    {
        // The readings measure at most this many of the points on screen - every so many of more.
        private const long MostPointsMeasured = 200_000;

        private const int ReadingsEveryMilliseconds = 250;

        private readonly Func<IEnumerable<VirtualScopeView>> thisScreens;
        private readonly Func<OscilloscopeEntry?> thisModel;
        private readonly DispatcherTimer thisTimer;

        // The recording, its triggers, the view it is drawn by and the frame on screen.
        private DeepReplay? thisReplay;
        private int thisFrame;

        // The moment of the trace held on the screen - null while the frame's own is shown - whether it is being dragged, and where to.
        private double? thisHeld;
        private bool thisDragged;
        private double? thisDraggedTo;
        private long thisReadingsSaidAt;

        // The view and the moment "as captured" goes back to.
        private (ReplayView View, double Moment)? thisStart;

        // `screens` those it is played on, asked each time; `model` the oscilloscope's steps, null the usual ones.
        public ScopeReplayPlayer(Func<IEnumerable<VirtualScopeView>> screens, Func<OscilloscopeEntry?> model)
        {
            this.thisScreens = screens;
            this.thisModel = model;

            // Below input and drawing: a frame that takes longer than the next is due slows the replay down, never the window.
            this.thisTimer = new DispatcherTimer(DeepReplay.FrameEvery, DispatcherPriority.Background, (_, _) =>
            {
                if (!ScopeReplayPlayer.StepsOnlyForTests)
                {
                    this.ShowNextFrame();
                }
            });
            this.thisTimer.Stop();
        }

        // For the UI tests, set as they start (TestAppBuilder): every replay shows a frame only as a test asks for it (ShowNextFrameForTests).
        // By its timer, on a slow runner, it played on between two lines of a test to a trace near the recording's end, where no drag
        // could move the screen as far (CI, 2026-12-06) - and where drawing a frame took longer than the next was due, the dispatcher's
        // RunJobs a test calls never came to an end: the run hung (CI, 2026-12-27). CRT's own loop takes input first, so it never does.
        internal static bool StepsOnlyForTests { get; set; }

        // Whether nothing is seen of it now - its window minimized.
        public Func<bool>? IsOutOfSight { get; init; }

        // The trace alone on its screens - no controls over the graph, no readings under it, nothing measured: a small replay, a baseline's
        // picture pointed at (RecordingHoverReplay).
        public bool ScreenOnly { get; init; }

        // A view of it shown: how it is replayed (Line) and its trigger may be others.
        public event EventHandler? ViewShown;

        // What the trace on screen measures, a few times a second.
        public event EventHandler<TraceMeasurements?>? Read;

        public event EventHandler? PauseChanged;

        public DeepTrace? Trace => this.thisReplay?.Trace;

        public ReplayView? View { get; private set; }

        public DeepReplayFrames Frames { get; private set; } = DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);

        public bool IsPaused { get; private set; }

        // ###########################################################################################
        // The part of the time selected - null for none - shown on every screen, the readings measuring it.
        // ###########################################################################################
        public ScopeSelection? Selection
        {
            get => this.thisSelection;
            set
            {
                if (value == this.thisSelection)
                {
                    return;
                }

                this.thisSelection = value;

                foreach (VirtualScopeView screen in this.thisScreens())
                {
                    screen.Selection = value;
                }

                this.thisReadingsSaidAt = 0;
                this.SelectionChanged?.Invoke(this, EventArgs.Empty);
                this.Show();
            }
        }

        private ScopeSelection? thisSelection;

        public event EventHandler? SelectionChanged;

        // The moment of the trace the mouse zoomed or dragged the view on, whose picture it then is - null once it is another view.
        public double? Chosen { get; private set; }

        // The moment of the trigger the trace on screen is drawn around - the one held, the frame's, or 0, the capture's own.
        public double Moment => this.thisHeld ?? (this.thisFrame < this.Frames.Moments.Count ? this.Frames.Moments[this.thisFrame] : 0);

        // How it is replayed, or why it stands still.
        public string Line => this.Trace is { } trace && this.View is { } view ? VirtualScopeWording.DeepReplayLine(trace, this.Frames, view) : string.Empty;

        // `screen` as one it is played on.
        public void Wire(VirtualScopeView screen)
        {
            // The trace, its trigger and its times moved together, a tenth of a division at a time - from where the drag has taken it, not
            // snapped, so that no small move is lost.
            screen.Panned += (_, divisions) =>
            {
                if (this.Trace is { } trace && this.View is { } view)
                {
                    double moment = this.Moment;
                    this.thisDragged = true;
                    this.thisDraggedTo = view.KeptOffset((this.thisDraggedTo ?? view.TimeOffset) - divisions * view.SecondsPerDivision, trace, moment);
                    this.View = view.MovedTo(this.thisDraggedTo.Value, trace, moment);
                    this.HoldAt(moment);
                }
            };
            screen.PanEnded += (_, _) =>
            {
                this.thisDragged = false;
                this.thisDraggedTo = null;

                // Its frames are those with the screen inside the recording where it now is.
                this.Follow(holds: true);
            };
            screen.Zoomed += (_, zoom) =>
            {
                if (this.Trace is { } trace && this.View is { } view)
                {
                    this.Chosen = this.Moment;
                    this.View = view.Zoomed(this.thisModel(), trace, zoom.Steps, zoom.Pointed, this.Moment);
                    this.Follow(holds: true);
                }
            };
            screen.Clicked += (_, _) =>
            {
                if (this.Trace is not null)
                {
                    this.Pause(!this.IsPaused);
                }
            };
            screen.DoubleClicked += (_, _) => this.CenterOnTrigger();
            screen.Selected += selected => this.Selection = selected;
            screen.Selection = this.thisSelection;
        }

        // ###########################################################################################
        // A kind of trigger picked in the screen's "Trigger type" (VirtualScopeWording.TriggerTypes): a rising edge, a falling one, or a pulse
        // - the one it was, or one it starts with. False with nothing replayed: live, it is the oscilloscope's, its host's to set.
        // ###########################################################################################
        public bool PickTriggerType(int type)
        {
            if (this.View is not { } view)
            {
                return false;
            }

            return type switch
            {
                0 => this.TriggerOn(TriggerEdges.Rising, null),
                1 => this.TriggerOn(TriggerEdges.Falling, null),
                _ => this.TriggerOn(view.TriggerSlope, view.Pulse ?? this.PulseToStartWith(true)),
            };
        }

        // A pulse picked, or its width turned - false with nothing replayed.
        public bool PickPulse(PulseTrigger pulse) => this.View is { } view && this.TriggerOn(view.TriggerSlope, pulse);

        // The pulse the other way up - its width the one it starts with, where it was none - false with nothing replayed.
        public bool PickPulseUp(bool high)
        {
            if (this.View is not { } view)
            {
                return false;
            }

            return view.Pulse?.High == high ||
                   this.TriggerOn(view.TriggerSlope, view.Pulse is { } pulse ? pulse with { High = high } : this.PulseToStartWith(high));
        }

        // ###########################################################################################
        // `trace` replayed - by the view its picture is drawn by, where it has one - and going on as it is when it is the one replayed already.
        // ###########################################################################################
        public void Start(DeepTrace trace, string? view = null)
        {
            foreach (VirtualScopeView screen in this.thisScreens())
            {
                screen.CanMove = true;
            }

            if (ReferenceEquals(this.Trace, trace))
            {
                return;
            }

            this.thisReplay = new DeepReplay(trace);
            this.thisStart = string.IsNullOrEmpty(view) ? null : ReplayView.OfPicture(trace, view);
            this.Pause(false);

            if (this.thisStart is { } start)
            {
                this.Chosen = start.Moment;
                this.View = start.View;
                this.Frames = DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);
                this.thisHeld = start.Moment;
                this.Follow(holds: true);
            }
            else
            {
                this.ShowAsCaptured();
            }

            this.thisTimer.Start();
        }

        public void Stop()
        {
            this.thisTimer.Stop();
            this.thisReplay = null;
            this.View = null;
            this.thisHeld = null;
            this.thisDragged = false;
            this.thisDraggedTo = null;

            foreach (VirtualScopeView screen in this.thisScreens())
            {
                screen.CanMove = false;
            }
        }

        public void ShowAsCaptured()
        {
            if (this.Trace is { } trace)
            {
                this.Chosen = null;
                this.View = ReplayView.Of(trace);
                this.Frames = DeepReplayFrames.StillFor(DeepReplayStill.NoTriggerLevel);
                this.thisFrame = 0;
                this.thisHeld = null;
                this.Follow(holds: false);
            }
        }

        // ###########################################################################################
        // The trigger back in the middle of the screen, all else as it is (owner request, 2026-12-04: "Doubleclicking in graph area should
        // keep V/DIV as-is but it should center at the horizontal trigger level (so I quickly can find back to that one again)" - a double-click
        // was "As captured" until then): the trigger shown, or the nearest one with a whole screen round it.
        // ###########################################################################################
        public void CenterOnTrigger()
        {
            if (this.Trace is not null && this.View is { } view)
            {
                this.View = view with { TimeOffset = 0 };
                this.Follow(holds: false);
                this.Chosen = this.Moment;
            }
        }

        public void Pause(bool pause)
        {
            this.IsPaused = pause;
            this.PauseChanged?.Invoke(this, EventArgs.Empty);
        }

        // ###########################################################################################
        // A control turned or a key pressed. False with nothing replayed.
        // ###########################################################################################
        public bool Turn(VirtualScopeControl control, int times = 1)
        {
            if (this.View is not { } view || this.Trace is not { } trace)
            {
                return false;
            }

            for (int i = 0; i < times; i++)
            {
                view = view.With(this.thisModel(), control, trace.Channel);
            }

            if (view != this.View)
            {
                // Paused, the same trace - but triggered elsewhere, or all of it on the screen, it is another.
                bool holds = this.IsPaused && view.TriggerLevel == this.View.TriggerLevel && control != VirtualScopeControl.TimeDivLonger;

                // Its volts and its 0 V move no trace; by any other step the view is one the mouse did not choose.
                if (control is VirtualScopeControl.TriggerLevelUp or VirtualScopeControl.TriggerLevelDown
                    or VirtualScopeControl.TimeDivLonger or VirtualScopeControl.TimeDivShorter)
                {
                    this.Chosen = holds ? this.Moment : null;
                }

                this.View = view;
                this.Follow(holds);
            }

            return true;
        }

        // ###########################################################################################
        // What it triggers on: an edge, or pulses - those it starts with where `pulse` says only which way up they are. False with nothing
        // replayed.
        // ###########################################################################################
        public bool TriggerOn(string edge, PulseTrigger? pulse)
        {
            if (this.View is not { } view)
            {
                return false;
            }

            if (view.TriggerSlope != edge || view.Pulse != pulse)
            {
                this.Chosen = null;
                this.View = view with { TriggerSlope = edge, Pulse = pulse };
                this.Follow(holds: false);
            }

            return true;
        }

        // The pulses a pulse trigger starts with, at the trigger level as it is.
        private PulseTrigger PulseToStartWith(bool high) =>
            this.thisReplay is { } replay && this.View?.TriggerLevel is double level ? replay.PulseToStartWith(level, high) : new PulseTrigger(high, false, 1e-6);

        // ###########################################################################################
        // The view on the screen as a picture is drawn by it ("" as captured), and what it is set to - of the trace paused on, else the one the
        // mouse zoomed or dragged it on. As captured and playing, by none: whichever trace that second showed was nobody's choice, and
        // there would be no way back to it.
        // ###########################################################################################
        public (string View, ScopeSettingsReading Settings)? Picture()
        {
            if (this.Trace is not { } trace || this.View is not { } view)
            {
                return null;
            }

            double moment = this.IsPaused ? this.Moment : this.Chosen ?? (view == ReplayView.Of(trace) ? 0 : this.Moment);

            return (view.PictureOf(trace, moment), view.Settings);
        }

        // The readings due again, at the next frame.
        public void SayReadingsAgain() => this.thisReadingsSaidAt = 0;

        internal void ShowNextFrameForTests() => this.ShowNextFrame();

        // ###########################################################################################
        // The frames worked out again for the view as it now is - going on from the frame nearest the one on screen, or
        // holding that one, as the mouse moved or zoomed it.
        // ###########################################################################################
        private void Follow(bool holds)
        {
            if (this.thisReplay is not { } replay || this.View is not { } view)
            {
                return;
            }

            double shown = this.Moment;
            this.Frames = replay.FramesFor(view);
            this.thisFrame = this.Frames.Moments.Count > 0 ? this.Frames.NearestTo(shown) : 0;
            this.thisHeld = holds ? shown : null;
            this.thisReadingsSaidAt = 0;
            this.ViewShown?.Invoke(this, EventArgs.Empty);
            this.Show();
        }

        // The trace around `moment` held on the screen, the one a picture is of - until the next frame plays on from there.
        private void HoldAt(double moment)
        {
            this.thisHeld = moment;
            this.Chosen = moment;
            this.Show();
        }

        private void ShowNextFrame()
        {
            if (this.IsPaused || this.thisDragged || this.thisReplay is null || this.Frames.Moments.Count < 2 || this.IsOutOfSight?.Invoke() == true)
            {
                return;
            }

            if (this.thisHeld is { } held)
            {
                this.thisFrame = this.Frames.NearestTo(held);
                this.thisHeld = null;
            }

            this.thisFrame = (this.thisFrame + 1) % this.Frames.Moments.Count;
            this.Show();
        }

        private void Show()
        {
            if (this.thisReplay is not { Trace: { } trace } replay || this.View is not { } view)
            {
                return;
            }

            IReadOnlyList<string> values = VirtualScopeWording.ControlValues(
                view.TriggerLevel, view.SecondsPerDivision, view.VoltsPerDivision, view.OffsetFor(trace.Channel),
                VirtualScopeWording.TriggerTypeOf(string.Empty, view.TriggerSlope, view.Pulse));

            foreach (VirtualScopeView screen in this.thisScreens())
            {
                if (!this.ScreenOnly)
                {
                    screen.ControlValues = values;
                }

                screen.ShowDeep(trace, view, this.Moment);
            }

            if (!this.ScreenOnly && Environment.TickCount64 - this.thisReadingsSaidAt >= ReadingsEveryMilliseconds)
            {
                this.thisReadingsSaidAt = Environment.TickCount64;
                double half = view.SecondsPerDivision * trace.ScreenDivisions / 2;
                double middle = this.Moment + view.TimeOffset;
                TraceMeasurements? measured = trace.MeasureBetween(
                    trace.IndexAt(middle - half), trace.IndexAt(middle + half) + 1, MostPointsMeasured);

                // Zoomed in to where nothing changes, its frequency and its duty cycle - the whole recording's - are none of what is seen.
                measured = measured is { IsSteady: false } && replay.Frequency is double hertz ? measured with { Frequency = hertz } : measured;
                measured = measured is { IsSteady: false } && replay.Duty is double duty ? measured with { Duty = duty } : measured;

                // A part selected: of it alone, under the graph - the line beside it stays the pin's.
                IReadOnlyList<(string Name, string Value)> readings = VirtualScopeWording.Readings(
                    this.thisSelection is { } selected ? selected.Measure(trace, this.Moment, MostPointsMeasured) : measured);

                foreach (VirtualScopeView screen in this.thisScreens())
                {
                    screen.Readings = readings;
                }

                this.Read?.Invoke(this, measured);
            }
        }
    }
}
