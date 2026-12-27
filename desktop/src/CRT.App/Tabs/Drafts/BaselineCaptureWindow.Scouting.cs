using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // BaselineCaptureWindow's LOOK AT A PIN BEFORE ITS CAPTURE, IN A ROUND GOING BY THE PROBE ALONE (see BaselineCaptureWindow.axaml.cs
    // for the file map; AutomaticRun.cs is the round). Out of AutomaticRun.cs since 2026-12-11 (code review: past ~1,500 lines).
    //
    //   - THE LIVE SCREENS OF THE TOUCH DECIDE THE TIME PER DIVISION ITS CAPTURE IS TAKEN AT (LiveScout; owner request, 2026-12-11, after
    //     rounds in which most pins of the 250425's U28 were captured twice: "re-investigate if you can come with a solid method for me
    //     holding down the probe on a pin, and then you evaluate via the incoming live-data what is the best T/DIV to capture this deep
    //     capture in"). The screens from the touch felt to the touch held (thisRunHeld) all BUSY - a logic swing with many edges - the pin
    //     is captured at the detail at once AND THAT CAPTURE KEPT, never taken again, longer (owner report, the same day, of U18's pin
    //     11, an address line taken again at 500 us a division for a pattern its capture guessed: "it looks all yellow ... I would have
    //     liked that it actually did the capture also in 50 us", where it still shows a heavily pulsing pin and zooms in to all its
    //     detail). Any other pin is LOOKED AT QUICKLY
    //     ON THE SAME TOUCH, the oscilloscope's own screen at the longest for a second or so (ScoutThenCaptureAsync), and captured ONCE at
    //     the time per division that shows four or five repeats of the slowest thing those screens show it do - the detail for a steady
    //     pin - with the trigger level halfway to where it goes (CaptureLongAtOnceAsync). That capture is kept whatever it reads
    //     (thisRunScouted): no "Redo" and no falling tones. Only what a single screen of the look showed - one dip in half a second, or
    //     the probe moving - is captured long and, reading steady after all, captured again at the detail. The screens are read at the
    //     time per division the oscilloscope says, whatever scale came with them (VirtualScopeReader asks again for a scale that has
    //     not followed). Where no look can be made - the oscilloscope not saying it is at the detail, a model with no longer step - the
    //     pin is captured at the detail and judged as before: steady, looked at again at the longest.
    //   - A PIN WHOSE SCREEN IS CUT OFF HAS THE OSCILLOSCOPE'S VOLTS RAISED FOR IT FIRST (ScreenClipping; owner report, 2026-12-11, of
    //     U18's 12 V supply pin captured at 1 V a division: "it shows as a pure flat line ... surely there must be some noise there?" -
    //     every point of it was the converter's top, 8.12 V): on the same touch, the volts a division a step up - and 0 V to the middle
    //     where its foot is cut off - until the screen holds the pin (WidenThenCaptureAsync), the pin then captured as any other, and the
    //     volts and 0 V the round went by put back once the pin is done with (PutRoundVoltsBack).
    // ###########################################################################################
    public partial class BaselineCaptureWindow
    {
        // The pin whose screen was cut off, the oscilloscope's volts raised for it (ScreenClipping) - null with none - and the volts a
        // division and 0 V the round went by before it, put back once the pin is done with (PutRoundVoltsBack).
        private BaselineCaptureTarget? thisRunVoltsTarget;
        private double thisRunVoltsBefore;
        private double thisRunZeroBefore;

        // How long the screens at new volts are waited for once the first is in, and how many are enough.
        private static readonly TimeSpan VoltsScreensWithin = TimeSpan.FromSeconds(0.4);

        private const int VoltsScreensEnough = 3;

        // The pin captured long at once for what a single screen of its look showed (LiveScout, not sure) - a capture of it that reads
        // steady after all is captured again at the detail. Null with none; let go of as the pin is done with.
        private BaselineCaptureTarget? thisRunLongAtOnce;

        // The pin whose capture's time per division its live screens decided (LiveScout): kept whatever it reads, never captured again,
        // longer. Null with none; let go of as the pin is done with.
        private BaselineCaptureTarget? thisRunScouted;

        // The live screens of the touch - from the one after it was felt, which may be the probe settling, to the one it is held on - each
        // with the time per division the oscilloscope said then. Null with the probe off the pin.
        private List<(VirtualScopeChannel Screen, double SecondsPerDivision)>? thisRunHeld;

        // The quick look at a pin (LiveScout) - while it goes, the screens the live readings bring at its time per division from
        // `thisLookFrom` on.
        private bool thisLooking;
        private List<VirtualScopeChannel>? thisLookScreens;
        private double thisLookTimeDiv;
        private long thisLookFrom;

        // ###########################################################################################
        // A quick look under way (ScoutThenCaptureAsync): the pin it set the longest time per division for, and the detail it goes back
        // to - null with none. A round stopped meanwhile puts the detail back itself, before its volts (LeaveRun; CI, 2026-12-17: set by
        // the look as it ended, it went to the oscilloscope after the round's own put-back).
        // ###########################################################################################
        private (BaselineCaptureTarget Pin, double Detail)? thisQuickLookAt;

        // A test holds the look open until it lets go, in place of the look's time - and sees how many screens it has taken - so that
        // what its screens show is the test's to say, one after the other.
        internal TaskCompletionSource? LookHeldForTests { get; set; }

        // A test holds the screens at raised volts being read until it lets go, past VoltsScreensWithin (CI, 2026-12-17: a test stopping
        // the round while they were read missed that 0.4 s on a loaded runner, and the round had gone on to wider volts and a look).
        internal TaskCompletionSource? WideningHeldForTests { get; set; }

        internal int LookScreensTakenForTests => this.thisLookScreens?.Count ?? 0;

        // How long the oscilloscope is given to say it is at the look's time per division - else the pin is captured as ever.
        private static readonly TimeSpan LookSettingsWithin = TimeSpan.FromSeconds(3);

        // ###########################################################################################
        // The live screens of a touch kept, from the one after it is felt to the one it is held on - a screen the oscilloscope sent again
        // once only, the latest LiveScout.MostDetailScreens of them. None once the probe is off the pin.
        // ###########################################################################################
        private void KeepHeldScreen(ProbeSign sign, VirtualScopeChannel? channel, double secondsPerDivision)
        {
            switch (sign)
            {
                case ProbeSign.Held:
                    this.thisRunHeld = [];
                    break;

                case ProbeSign.None or ProbeSign.Touched:
                    if (this.thisRunHeld is { } held && channel is not null &&
                        (held.Count == 0 || !held[^1].Screen.Codes.AsSpan().SequenceEqual(channel.Codes)))
                    {
                        held.Add((channel, secondsPerDivision));

                        if (held.Count > LiveScout.MostDetailScreens)
                        {
                            held.RemoveAt(0);
                        }
                    }

                    break;

                default:
                    this.thisRunHeld = null;
                    break;
            }
        }

        // ###########################################################################################
        // THE PIN SHOWN CAPTURED, AS ITS LIVE SCREENS SAY - a round going by the probe alone, deep, on what the touch was felt on. A screen
        // cut off at an end of the oscilloscope's converter has the volts raised for the pin first (WidenThenCaptureAsync); then the time
        // per division of its capture is decided (ScoutOrCaptureAsync). Nothing may leave it: no one awaits a round's work - a look that
        // fails is said on the "Something went wrong" card and the round stopped, what it set put back (a third code review, 2026-12-11:
        // it went unseen, its "Looking quickly" left standing and the oscilloscope at what the look had set).
        // ###########################################################################################
        private async Task CaptureOrLookFirstAsync(BaselineCaptureTarget shown, VirtualScopeChannel? felt)
        {
            try
            {
                await this.CaptureOrLookFirstUnguardedAsync(shown, felt);
            }
            catch (Exception ex)
            {
                Logger.Critical($"Looking at a pin before its capture, while going round the pins, failed - [{ex}]");

                // Back at the round's detail, as a look given up leaves it - a quick look set the longest itself.
                if (this.CurrentForTests is { } pin)
                {
                    this.PutRoundSettingsBack();
                    this.PutRoundVoltsBack();
                    this.SetDetailTimeDiv(pin);
                }

                this.StopRun(null);
            }
        }

        private Task CaptureOrLookFirstUnguardedAsync(BaselineCaptureTarget shown, VirtualScopeChannel? felt)
        {
            if (felt is null || this.IsEnterToCapture || !this.IsDeepWanted || this.thisHost?.Scope is not { DeepCapture: not null } ||
                this.thisKnownSettings is not { } known)
            {
                return this.CaptureInRunAsync();
            }

            // Once a pin: one still cut off with no step further up is captured as it is.
            if (!ReferenceEquals(this.thisRunVoltsTarget, shown) && ScreenClipping.Of(felt.Codes).Any)
            {
                return this.WidenThenCaptureAsync(shown, felt);
            }

            return this.ScoutOrCaptureAsync(
                shown, this.thisRunHeld is { Count: > 0 } held ? held : [(Screen: felt, known.SecondsPerDivision)]);
        }

        // ###########################################################################################
        // THE TIME PER DIVISION OF THE PIN'S CAPTURE DECIDED BY ITS LIVE SCREENS (LiveScout; owner request, 2026-12-11: "you evaluate via the
        // incoming live-data what is the best T/DIV to capture this deep capture in"): `touch` the screens of the touch - the one it is
        // held on where none was kept (a ground pin, never felt) - the oscilloscope saying it is at the detail time per division, the
        // pin's first capture. Busy on every screen of the touch, it is captured at the detail at once and that capture kept (owner
        // report, the same day: a busy address line taken again at ten times the time per division "looks all yellow"); any other pin is
        // looked at quickly at the longest first (ScoutThenCaptureAsync). Where none of that holds, captured as ever.
        // ###########################################################################################
        private Task ScoutOrCaptureAsync(BaselineCaptureTarget shown, IReadOnlyList<(VirtualScopeChannel Screen, double SecondsPerDivision)> touch)
        {
            if (!ReferenceEquals(this.thisRunLongerTarget, shown) &&
                this.thisHost?.Scope is { DeepCapture: { } profile } scope &&
                AutomaticView.DetailTimeDiv(scope.Model, profile) is double detail &&
                LiveScout.LookTimeDivOf(scope.Model) is double longest && longest > detail * AutomaticView.HoldsAlready &&
                this.thisKnownSettings is { } known && IsAtStep(known.SecondsPerDivision, detail))
            {
                ScoutScreen[] screens =
                [
                    .. touch
                        .Where(kept => IsAtStep(kept.SecondsPerDivision, detail))
                        .Select(kept => ScoutScreen.Of(kept.Screen, detail, profile.ScreenDivisions)),
                ];

                this.thisRunScouted = null;

                if (LiveScout.IsBusy(screens))
                {
                    Logger.Info($"Pin [{shown.Step.PinText}] is busy on the {screens.Length} screens of the touch - captured at the detail, and kept");
                    this.thisRunScouted = shown;
                    return this.CaptureInRunAsync();
                }

                if (screens.Length > 0)
                {
                    return this.ScoutThenCaptureAsync(shown, screens, detail, longest, profile.ScreenDivisions);
                }
            }

            return this.CaptureInRunAsync();
        }

        // ###########################################################################################
        // THE PIN'S SCREEN IS CUT OFF: THE OSCILLOSCOPE'S VOLTS RAISED FOR IT, ON THE SAME TOUCH (ScreenClipping; owner report, 2026-12-11:
        // a 12 V pin captured at 1 V a division was "a pure flat line"). The volts a division and 0 V it says, set; once the oscilloscope
        // says it is there, its screens from then on - the first few, or what came within VoltsScreensWithin: a pin still cut off sends
        // the very same points again and again - and widened again while those are cut off, ScreenClipping.MostSteps times at most. Then
        // the pin is captured as any other, by the screens at the new volts (ScoutOrCaptureAsync). What the round went by is put back
        // once the pin is done with (PutRoundVoltsBack). An oscilloscope that never says it is there: the pin captured as it is.
        // ###########################################################################################
        private async Task WidenThenCaptureAsync(BaselineCaptureTarget shown, VirtualScopeChannel felt)
        {
            Round? run = this.thisRun;
            OscilloscopeEntry? model = this.thisHost?.Scope?.Model;
            VirtualScopeChannel seen = felt;
            var screens = new List<VirtualScopeChannel>();
            double timeDiv = this.thisKnownSettings?.SecondsPerDivision ?? 0;

            this.thisLooking = true;

            try
            {
                for (int step = 0; step < ScreenClipping.MostSteps; step++)
                {
                    // The round over meanwhile - its volts put back already - or another pin: nothing widened any more (a third code
                    // review, 2026-12-11: the widened volts were taken for the round's, and set wider still over a round ended).
                    if (!this.IsLookStillWanted(run, shown))
                    {
                        break;
                    }

                    ClippedEnds clipped = ScreenClipping.Of(seen.Codes);

                    if (ScreenClipping.Wider(clipped, seen.Settings.VoltsPerDivision, seen.Settings.Offset, model) is not { } wider)
                    {
                        break;
                    }

                    string volts = BaselineSettingWords.VoltsDiv(wider.VoltsPerDivision) ?? string.Empty;

                    if (!ReferenceEquals(this.thisRunVoltsTarget, shown))
                    {
                        this.thisRunVoltsTarget = shown;
                        this.thisRunVoltsBefore = seen.Settings.VoltsPerDivision;
                        this.thisRunZeroBefore = seen.Settings.Offset;
                    }

                    Logger.Info(string.Create(
                        CultureInfo.InvariantCulture,
                        $"Pin [{shown.Step.PinText}]'s screen is cut off at {clipped.Where} at {BaselineSettingWords.VoltsDiv(seen.Settings.VoltsPerDivision)} a division - set to {volts} a division, 0 V {wider.ZeroVolts:0.###} V from the middle"));
                    this.ShowRun(VirtualScopeWording.RunWidening(volts));
                    this.SetRunVolts(shown, wider.VoltsPerDivision, wider.ZeroVolts);
                    await this.thisScopeSet;

                    var clock = Stopwatch.StartNew();

                    while (this.thisKnownSettings is null && clock.Elapsed < LookSettingsWithin && this.IsLookStillWanted(run, shown))
                    {
                        await Task.Delay(PauseBetweenReadings);
                    }

                    if (this.thisKnownSettings?.Channels.FirstOrDefault() is not { } channel || !this.IsLookStillWanted(run, shown) ||
                        !IsAtStep(channel.VoltsPerDivision, wider.VoltsPerDivision))
                    {
                        Logger.Info($"Pin [{shown.Step.PinText}]: the oscilloscope does not say it is at {volts} a division - captured as it is");
                        break;
                    }

                    screens.Clear();
                    timeDiv = this.thisKnownSettings.SecondsPerDivision;
                    this.thisLookTimeDiv = timeDiv;
                    this.thisLookFrom = Environment.TickCount64;
                    this.thisLookScreens = screens;
                    clock.Restart();

                    while (screens.Count == 0 && clock.Elapsed < LookSettingsWithin && this.IsLookStillWanted(run, shown))
                    {
                        await Task.Delay(PauseBetweenReadings);
                    }

                    clock.Restart();

                    while (screens.Count < VoltsScreensEnough &&
                           (clock.Elapsed < VoltsScreensWithin || this.WideningHeldForTests is { Task.IsCompleted: false }) &&
                           this.IsLookStillWanted(run, shown))
                    {
                        await Task.Delay(PauseBetweenReadings);
                    }

                    this.thisLookScreens = null;

                    if (screens.Count == 0)
                    {
                        break;
                    }

                    seen = screens[^1];
                }
            }
            finally
            {
                this.thisLookScreens = null;
                this.thisLooking = false;
            }

            // Another pin, the round over or the oscilloscope gone: what was set is put back as that is seen to.
            if (!this.IsLookStillWanted(run, shown))
            {
                return;
            }

            // What decides its time per division: the pin as the screen now holds it. What the capture is held against stays the screen
            // the touch was felt on (thisRunFelt) - cut off, and so not the air: a probe that left meanwhile is told by it (ProbeSlip).
            this.thisRunHeld = null;

            await this.ScoutOrCaptureAsync(shown, [.. (screens.Count > 0 ? screens : [seen]).Select(screen => (screen, timeDiv))]);
        }

        // ###########################################################################################
        // The oscilloscope set to `volts` a division with 0 V `zeroVolts` from the middle of its screen, after any setting under way - the
        // volts first: 0 V is set in volts, as far as it may go at the volts a division the oscilloscope has by then. What it is set to
        // is read again a moment after, as 0 V goes in turn with all else and a scale follows new volts a little late.
        // ###########################################################################################
        private void SetRunVolts(BaselineCaptureTarget pin, double volts, double zeroVolts)
        {
            if (this.thisHost is not { Scope: { } scope } host || BaselineSettingWords.VoltsDiv(volts) is not { } words ||
                !this.SetsNow(() => this.SetRunVolts(pin, volts, zeroVolts)))
            {
                return;
            }

            var setting = new ComponentImageEntry
            {
                BoardLabel = host.ShownLabel,
                Pin = pin.Step.PinText,
                VoltsDiv = words,
            };

            this.thisScopeSet = this.SetVoltsAfterAsync(this.thisScopeSet, scope, setting, zeroVolts);
            this.WantSettings();
        }

        private async Task SetVoltsAfterAsync(Task before, IBaselineScope scope, ComponentImageEntry setting, double zeroVolts)
        {
            await before;
            await BaselineCaptureWindow.SetScopeAsync(scope, setting);
            scope.SetZero(zeroVolts);
            this.WantSettings();
            this.thisSettingsAgainAt = Environment.TickCount64 + SettingsAgainAfterMilliseconds;

            // A pin shown meanwhile, its set-up waiting behind this one (SendScopeWantedAsync).
            await this.SendScopeWantedAsync(scope);
        }

        // The pin whose volts were raised, done with: the volts a division and 0 V the round went by before it, put back.
        private void PutRoundVoltsBack()
        {
            if (this.thisRunVoltsTarget is not { } target)
            {
                return;
            }

            this.thisRunVoltsTarget = null;
            this.SetRunVolts(target, this.thisRunVoltsBefore, this.thisRunZeroBefore);
        }

        // ###########################################################################################
        // THE PIN CAPTURED AT ONCE AT `longer` A DIVISION (LiveScout) - on the same touch, with no second capture and no "Redo": the
        // oscilloscope set to it - and `trigger` volts, given - unless it is `alreadySet`, and once it says it is there, the pin captured, as
        // captured again, longer: the round's time per division and trigger level put back once the pin is done with (PutRoundSettingsBack).
        // `steady`: what a single screen of the look showed - a capture that reads steady after all is captured again at the detail
        // (TakeDeepCaptureAsync). An oscilloscope that never says it is there: the pin captured at the detail, as ever.
        // ###########################################################################################
        private async Task CaptureLongAtOnceAsync(BaselineCaptureTarget shown, double detail, double longer, double? trigger, bool steady, bool alreadySet)
        {
            Round? run = this.thisRun;
            string at = MicroSign.Shown(BaselineSettingWords.TimeDiv(longer));
            double? triggerBefore = this.thisKnownSettings?.TriggerLevel;
            bool isThere = false;

            this.PutRoundSettingsBack();
            this.thisRunLongerTarget = shown;
            this.thisRunLongerCaptures = 1;
            this.thisRunTimeDivBefore = detail;
            this.thisRunTriggerBefore = trigger is null ? null : triggerBefore;
            this.thisRunLongAtOnce = steady ? shown : null;

            // Busy as a look is - nothing felt or lifted meanwhile - with the live screen still read, for the settings to come back.
            this.thisLooking = true;

            try
            {
                this.ShowRun(VirtualScopeWording.RunLongAtOnce(at));

                if (!alreadySet)
                {
                    this.SetRunTimeDiv(shown, longer, trigger);
                    await this.thisScopeSet;
                }

                var clock = Stopwatch.StartNew();

                while (this.thisKnownSettings is null && clock.Elapsed < LookSettingsWithin && this.IsLookStillWanted(run, shown))
                {
                    await Task.Delay(PauseBetweenReadings);
                }

                isThere = this.thisKnownSettings is { } known && IsAtStep(known.SecondsPerDivision, longer);
            }
            finally
            {
                this.thisLooking = false;
            }

            if (!this.IsLookStillWanted(run, shown))
            {
                this.PutRoundSettingsBack();
                this.thisRunScouted = null;
                return;
            }

            if (!isThere)
            {
                // Captured at the detail, as ever - judged by its capture, not kept as the screens asked for another (code review,
                // 2026-12-11: a steady reading there was kept, never looked at longer).
                Logger.Info($"Pin [{shown.Step.PinText}] not captured at {at} a division at once: the oscilloscope does not say it is there - captured at the detail");
                this.PutRoundSettingsBack();
                this.thisRunScouted = null;
                await this.CaptureInRunAsync();
                return;
            }

            Logger.Info($"Pin [{shown.Step.PinText}] captured at {at} a division at once, as its live screens ask{(steady ? " - shown by one screen alone" : string.Empty)}");
            await this.CaptureInRunAsync();
        }

        // ###########################################################################################
        // THE QUICK LOOK, AND THE PIN CAPTURED ONCE AS IT SAYS: the oscilloscope set to the longest; once it says it is there, its screens
        // from SettleScreens screens' time on - what it drew before a sweep at the new time per division could fill one let go of - for
        // LookScreens screens' time. With the screens of the touch they say what the slowest thing the pin does is (LiveScout), and the
        // pin is captured at the time per division that shows a few repeats of it - at once where the oscilloscope is, at the longest, or
        // set to it first (CaptureLongAtOnceAsync), or back at the detail for a steady pin - and that capture kept whatever it reads
        // (thisRunScouted). An oscilloscope that never says it is at the longest is not looked at - the pin captured at the detail, its
        // capture's own judgement deciding the rest, as ever.
        // ###########################################################################################
        private async Task ScoutThenCaptureAsync(BaselineCaptureTarget shown, IReadOnlyList<ScoutScreen> touch, double detail, double longest, int divisions)
        {
            Round? run = this.thisRun;
            OscilloscopeEntry? model = this.thisHost?.Scope?.Model;
            var screens = new List<VirtualScopeChannel>();
            string at = MicroSign.Shown(BaselineSettingWords.TimeDiv(longest));

            this.thisLooking = true;

            try
            {
                this.ShowRun(VirtualScopeWording.RunQuickLook(at));
                this.SetRunTimeDiv(shown, longest, null);
                this.thisQuickLookAt = (shown, detail);
                await this.thisScopeSet;

                var clock = Stopwatch.StartNew();

                while (this.thisKnownSettings is null && clock.Elapsed < LookSettingsWithin && this.IsLookStillWanted(run, shown))
                {
                    await Task.Delay(PauseBetweenReadings);
                }

                if (this.thisKnownSettings is { } known && IsAtStep(known.SecondsPerDivision, longest) && this.IsLookStillWanted(run, shown))
                {
                    TimeSpan screen = LiveScout.ScreenTime(longest, divisions);
                    this.thisLookTimeDiv = longest;
                    this.thisLookFrom = Environment.TickCount64 + (long)(screen.TotalMilliseconds * LiveScout.SettleScreens);
                    this.thisLookScreens = screens;
                    await (this.LookHeldForTests?.Task ?? Task.Delay(screen * (LiveScout.SettleScreens + LiveScout.LookScreens)));
                }
                else
                {
                    Logger.Info($"Pin [{shown.Step.PinText}] not looked at quickly: the oscilloscope does not say it is at {at} a division");
                }
            }
            finally
            {
                // A round over meanwhile let go of it already - and a round begun since may hold its own look.
                if (ReferenceEquals(this.thisRun, run))
                {
                    this.thisQuickLookAt = null;
                }

                this.thisLookScreens = null;
                this.thisLooking = false;
            }

            // Another pin, the oscilloscope gone, a question asked: back at the detail. The round over: nothing - its end put the detail
            // back already (LeaveRun), and set here it went to the oscilloscope after the round's own put-back.
            if (!this.IsLookStillWanted(run, shown))
            {
                if (ReferenceEquals(this.thisRun, run))
                {
                    this.SetRunTimeDiv(shown, detail, null);
                }

                return;
            }

            // Not looked at: at the detail, as ever.
            if (screens.Count == 0)
            {
                this.SetRunTimeDiv(shown, detail, null);
                await this.CaptureInRunAsync();
                return;
            }

            ScoutChoice choice = LiveScout.Of(touch, [.. screens.Select(screen => ScoutScreen.Of(screen, longest, divisions))], model, detail, longest);
            string chosen = MicroSign.Shown(BaselineSettingWords.TimeDiv(choice.TimeDiv));

            Logger.Info(string.Create(
                CultureInfo.InvariantCulture,
                $"Pin [{shown.Step.PinText}] looked at quickly at {at} a division, {touch.Count} screens of the touch and {screens.Count} of the look: {choice.Why} - captured at {chosen} a division{(choice.Trigger is double level ? $", triggered at {level:0.0#} V" : string.Empty)}{(choice.IsSure ? string.Empty : ", not sure")}"));

            this.thisRunScouted = shown;

            // Longer than the detail: captured there at once - the oscilloscope at the longest already, or set to the step it says, and to
            // the trigger level halfway to where the pin goes (an edge trigger's; a pulse trigger is left as it is).
            if (choice.TimeDiv > detail * AutomaticView.HoldsAlready)
            {
                // Only where the level it is set at now is known, to be put back after it (code review, 2026-12-11: unknown, the pin's level
                // stayed for every pin after it).
                double? trigger = this.thisKnownSettings is { Pulse: null, TriggerLevel: not null } ? choice.Trigger : null;

                await this.CaptureLongAtOnceAsync(
                    shown, detail, choice.TimeDiv, trigger, steady: !choice.IsSure, alreadySet: trigger is null && IsAtStep(choice.TimeDiv, longest));
                return;
            }

            this.SetRunTimeDiv(shown, detail, null);
            await this.CaptureInRunAsync();
        }

        // Still the round it was asked in, on the pin it was asked for, with the oscilloscope there - and nothing being asked about the
        // captures waiting: a look ended by the question captures nothing, and the pin is felt anew once it is answered (a third code
        // review, 2026-12-11: its capture was refused under the question, and that ended the round).
        private bool IsLookStillWanted(Round? run, BaselineCaptureTarget shown) =>
            run is not null && ReferenceEquals(this.thisRun, run) && ReferenceEquals(this.CurrentForTests, shown) && this.thisConnected &&
            !this.thisClosed && !this.thisAskingNow;

        // A live screen at the look's time per division, from when it counts, and not the very screen taken last - taken.
        private void TakeLookScreen(VirtualScopeFrame frame)
        {
            if (this.thisLookScreens is { } screens && Environment.TickCount64 >= this.thisLookFrom &&
                IsAtStep(frame.Settings.SecondsPerDivision, this.thisLookTimeDiv) && frame.Channels.FirstOrDefault() is { } channel &&
                (screens.Count == 0 || !screens[^1].Codes.AsSpan().SequenceEqual(channel.Codes)))
            {
                screens.Add(channel);
            }
        }

        // A setting of the oscilloscope as said - a time or volts per division - against one CRT knows, its words rounded as they are written.
        private static bool IsAtStep(double said, double wanted) => Math.Abs(said - wanted) <= 1e-3 * Math.Abs(wanted);
    }
}
