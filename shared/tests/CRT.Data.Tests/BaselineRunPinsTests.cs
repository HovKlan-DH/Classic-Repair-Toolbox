using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// BaselineRunPins - "Capture from oscilloscope pin-by-pin" (owner requests, 2026-11-18: "how I easily can take an entire
// oscilloscope baseline in one go - e.g. for updating it", and "Maybe the user can easily select the pins in scope?"; 2026-11-20,
// a window of its own): which pins a run can go round, the quick picks of them, the steps - every baseline of a pin, else one new
// one - and going round the steps picked.
// ###########################################################################################
public sealed class BaselineRunPinsTests
{
    private static readonly ComponentPinEntry[] Pinout =
    [
        new() { Pin = "1", Name = "1A", Direction = "Input" },
        new() { Pin = "3", Name = "1Y", Direction = "Output" },
        new() { Pin = "7", Name = "GND", Direction = "Ground" },
        new() { Pin = "14", Name = "VCC", Direction = "Power" },
    ];

    private static ComponentImageEntry Baseline(string pin, string name, string file) =>
        new() { BoardLabel = "U27", Pin = pin, Name = name, File = file };

    // The steps of the run's lines over `pins`.
    private static List<BaselineRunStep> Steps(IEnumerable<BaselineRunPin> pins, IReadOnlyList<ComponentImageEntry> baselines) =>
        BaselineRunPins.Lines(pins, baselines).Select(line => line.Step).ToList();

    // ###########################################################################################
    // A baseline with a recording and no image (2026-12-02) is known by its recording: its line captures it again, keeps it as the
    // draft is read again, and follows an "Undo" of a deep capture put in place of an image.
    // ###########################################################################################
    [Fact]
    public void A_baseline_with_a_recording_and_no_image_is_known_by_its_recording()
    {
        var recorded = new ComponentImageEntry { BoardLabel = "U27", Pin = "3", Name = "1Y", Recording = "Scope baseline/U27_3.crtrec" };
        ComponentImageEntry image = Baseline("1", "1A", "Scope baseline/U27_1.png");
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, datasheet: null, [image, recorded]);
        List<BaselineRunStep> steps = Steps(pins, [image, recorded]);
        BaselineRunStep third = steps.Single(step => step.PinText == "3");
        BaselineRunStep first = steps.Single(step => step.PinText == "1");

        Assert.Equal(("Scope baseline/U27_3.crtrec", true), (third.OriginalFile, third.IsUpdate));

        first.Captured("Scope baseline/U27_1_1A.crtrec");
        var deep = new ComponentImageEntry { BoardLabel = "U27", Pin = "1", Name = "1A", Recording = "Scope baseline/U27_1_1A.crtrec" };

        IReadOnlyList<BaselineRunLine> after = BaselineRunPins.Follow(steps, pins, [recorded, deep]);
        Assert.Equal(1, after.Single(line => ReferenceEquals(line.Step, first)).Row);
        Assert.Equal(0, after.Single(line => ReferenceEquals(line.Step, third)).Row);
        Assert.True(first.IsCaptured);

        BaselineRunPins.Follow(steps, pins, [image, recorded]);
        Assert.False(first.IsCaptured);
    }

    // The case's every pin, in number order, each with what the pinout says of it - and how many baselines it has.
    [Fact]
    public void The_pins_are_the_cases_in_number_order_with_the_pinouts_names_and_directions()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(
            "DIP-14",
            Pinout,
            datasheet: null,
            [Baseline("3", "1Y", "Scope baseline/U27_3.png"), Baseline("3", "1Y", "Scope baseline/U27_3_b.png")]);

        Assert.Equal(Enumerable.Range(1, 14).Select(number => number.ToString()), pins.Select(pin => pin.Pin));
        Assert.Equal(("1Y", "Output", 2), (pins[2].Name, pins[2].Direction, pins[2].Baselines));
        Assert.Equal(("", "", 0), (pins[1].Name, pins[1].Direction, pins[1].Baselines));
        Assert.Equal(3, pins[2].Number);
    }

    // ###########################################################################################
    // With no case CRT can count, the pins are those the pinout and the baselines name - one per NUMBER, so "2 [64K]" is pin 2
    // - and a pin named rather than numbered (a regulator's "12V") comes after them.
    // ###########################################################################################
    [Fact]
    public void Without_a_case_the_pins_are_those_named_one_per_number_and_a_named_pin_after_them()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(
            package: null,
            [new ComponentPinEntry { Pin = "5", Name = "OUT" }],
            datasheet: null,
            [Baseline("12V", "Supply", "a.png"), Baseline("2 [64K]", "D0", "b.png"), Baseline("2", "D0", "c.png")]);

        Assert.Equal(["2", "5", "12V"], pins.Select(pin => pin.Pin));
        Assert.Equal((2, "D0"), (pins[0].Baselines, pins[0].Name));
        Assert.Null(pins[2].Number);
    }

    // ###########################################################################################
    // A CHIP CRT HOLDS THE DATASHEET OF, TYPED WITH NO CASE, GOES ROUND EVERY PIN OF IT (code review, 2026-11-22: the pane draws its
    // whole case, but the run had no pins - or only those with a baseline - and a pin clicked on the case found no line).
    // ###########################################################################################
    [Fact]
    public void With_no_case_typed_the_datasheets_pins_are_gone_round()
    {
        KiCadPin[] datasheet = [.. Enumerable.Range(1, 14).Select(number => new KiCadPin(number.ToString(), $"P{number}", "Input", string.Empty))];

        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(
            package: null,
            [],
            datasheet,
            [Baseline("3", "1Y", "a.png"), Baseline("6", "2Y", "b.png")]);

        Assert.Equal(Enumerable.Range(1, 14).Select(number => number.ToString()), pins.Select(pin => pin.Pin));
        Assert.Equal(("P1", "Input", 0), (pins[0].Name, pins[0].Direction, pins[0].Baselines));
        Assert.Equal(1, pins[2].Baselines);
    }

    // A pin the pinout does not name takes the datasheet's name and direction, else - its name - its first baseline's.
    [Fact]
    public void A_pin_the_pinout_leaves_out_takes_the_datasheets_name_and_direction_else_a_baselines_name()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(
            "DIP-14",
            [],
            [new KiCadPin("2", "1B", "Input", string.Empty)],
            [Baseline("4", "2A", "a.png")]);

        Assert.Equal(("1B", "Input"), (pins[1].Name, pins[1].Direction));
        Assert.Equal(("2A", ""), (pins[3].Name, pins[3].Direction));
    }

    // ###########################################################################################
    // The quick picks: the pins with a baseline, the pins without one, every pin. GROUND, SUPPLY AND UNCONNECTED PINS ARE
    // PICKED AS ANY OTHER (owner report, 2026-11-18: "Pins without a baseline" left out GND and VCC - "This is wrong, as also
    // those pins should be measured").
    // ###########################################################################################
    [Fact]
    public void The_quick_picks_leave_no_pin_out_for_its_direction()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(
            "DIP-14",
            [.. Pinout, new ComponentPinEntry { Pin = "13", Direction = "Not connected" }],
            datasheet: null,
            [Baseline("3", "1Y", "a.png"), Baseline("14", "VCC", "b.png")]);

        Assert.Equal(["3", "14"], BaselineRunPins.WithBaseline(pins).Select(pin => pin.Pin));

        IReadOnlyList<BaselineRunPin> without = BaselineRunPins.WithoutBaseline(pins);
        Assert.Equal(12, without.Count);
        Assert.Contains(without, pin => pin.Pin == "7");
        Assert.Contains(without, pin => pin.Pin == "13");
        Assert.DoesNotContain(without, pin => pin.Pin is "3" or "14");

        Assert.Equal(14, BaselineRunPins.EveryPin(pins).Count);
    }

    // ###########################################################################################
    // The steps: each baseline of a pin picked - its own pin text, signal name and file, a pin measured twice twice - and one
    // new baseline, named as the pin, for a pin picked with none - the pins in the order given, a pin's baselines in the order
    // the component lists them.
    // ###########################################################################################
    [Fact]
    public void Each_baseline_of_a_pin_picked_is_a_step_and_a_pin_with_none_gets_a_new_one()
    {
        ComponentImageEntry[] baselines =
        [
            Baseline("3", "1Y", "Scope baseline/U27_3.png"),
            Baseline("1", "1A", "Scope baseline/U27_1.png"),
            Baseline("3 [running]", "1Y", "Scope baseline/U27_3_b.png"),
        ];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);

        IReadOnlyList<BaselineRunStep> steps = Steps([pins[0], pins[1], pins[2]], baselines);

        Assert.Equal(
            [("1", "1A", "Scope baseline/U27_1.png", true), ("2", "", "", false), ("3", "1Y", "Scope baseline/U27_3.png", true), ("3 [running]", "1Y", "Scope baseline/U27_3_b.png", true)],
            steps.Select(step => (step.PinText, step.Name, step.File, step.IsUpdate)));
    }

    // ###########################################################################################
    // A CAPTURE IS IN THE DRAFT AS IT IS TAKEN (owner request, 2026-12-06: "Remove "Previous pin" and "Accept and continue to next pin",
    // as this now will be handled in the capture part"): a new step's capture is its file at once - still the new baseline it was, not
    // one the component had.
    // ###########################################################################################
    [Fact]
    public void A_new_step_is_named_as_its_pin_and_its_capture_is_its_file_at_once()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, []);
        BaselineRunStep step = Assert.Single(Steps([pins[0]], []));

        Assert.Equal(("1", "1A", false, false), (step.PinText, step.Name, step.IsUpdate, step.IsCaptured));

        step.Captured(" Scope baseline/U27_1_1A.png ");

        Assert.Equal(("Scope baseline/U27_1_1A.png", "", true, false), (step.File, step.OriginalFile, step.IsCaptured, step.IsUpdate));
    }

    // A capture taken again replaces the one before as the step's file; the baseline the run started from stays what it started from.
    [Fact]
    public void A_capture_taken_again_is_the_steps_file_and_the_baseline_it_started_from_is_kept()
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, [Baseline("1", "1A", "Scope baseline/U27_1.png")]);
        BaselineRunStep step = Steps([pins[0]], [Baseline("1", "1A", "Scope baseline/U27_1.png")])[0];

        Assert.Equal(("Scope baseline/U27_1.png", false), (step.File, step.IsCaptured));

        step.Captured("Scope baseline/U27_1_1A.png");
        Assert.Equal(("Scope baseline/U27_1_1A.png", true), (step.File, step.IsCaptured));

        step.Captured("Scope baseline/U27_1_1A_2.png");
        Assert.Equal(
            ("Scope baseline/U27_1_1A_2.png", "Scope baseline/U27_1.png", true, true),
            (step.File, step.OriginalFile, step.IsUpdate, step.IsCaptured));
    }

    // Steps of pins 1 to `count` of a DIP, the ones in `picked` checked.
    private static List<BaselineRunStep> StepsOf(int count, int[] picked)
    {
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of($"DIP-{count}", [], null, []);
        List<BaselineRunStep> steps = Steps(pins, []).ToList();

        foreach (BaselineRunStep step in steps)
        {
            step.IsPicked = picked.Contains(step.Pin.Number!.Value);
        }

        return steps;
    }

    // ###########################################################################################
    // Left and Right go round the picked pins, past either end - the pin it is on when it is the only one - and with none picked
    // round every pin (owner request, 2026-12-06: "Arrow Left/Right: Go to previous/next pin").
    // ###########################################################################################
    [Fact]
    public void Left_and_right_go_round_the_picked_pins_past_either_end_and_every_pin_with_none_picked()
    {
        List<BaselineRunStep> steps = StepsOf(8, picked: [2, 4, 6]);

        Assert.Equal(3, BaselineRunPins.Neighbour(steps, 1, 1));
        Assert.Equal(5, BaselineRunPins.Neighbour(steps, 1, -1));
        Assert.Equal(1, BaselineRunPins.Neighbour(steps, 5, 1));

        // From a pin not picked, the picked one either side.
        Assert.Equal(1, BaselineRunPins.Neighbour(steps, 0, 1));
        Assert.Equal(5, BaselineRunPins.Neighbour(steps, 0, -1));

        List<BaselineRunStep> one = StepsOf(8, picked: [4]);
        Assert.Equal(3, BaselineRunPins.Neighbour(one, 3, 1));

        List<BaselineRunStep> none = StepsOf(8, picked: []);
        Assert.Equal(4, BaselineRunPins.Neighbour(none, 3, 1));
        Assert.Equal(2, BaselineRunPins.Neighbour(none, 3, -1));
        Assert.Equal(0, BaselineRunPins.Neighbour(none, 7, 1));
        Assert.Equal(7, BaselineRunPins.Neighbour(none, 0, -1));
        Assert.Equal(-1, BaselineRunPins.Neighbour([], -1, 1));
    }

    // ###########################################################################################
    // A pin clicked on the case goes to its first step - "2" finds "2 [64K]" too - and none for a pin the component has no step of.
    // ###########################################################################################
    [Fact]
    public void A_pin_clicked_is_found_as_its_first_step_whatever_its_baseline_writes_after_the_number()
    {
        ComponentImageEntry[] baselines =
        [
            Baseline("2 [64K]", "D0", "a.png"),
            Baseline("2", "D0", "b.png"),
            Baseline("12V", "Supply", "c.png"),
        ];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of(null, [new ComponentPinEntry { Pin = "1" }], null, baselines);
        IReadOnlyList<BaselineRunStep> steps = Steps(pins, baselines);

        Assert.Equal(["1", "2 [64K]", "2", "12V"], steps.Select(step => step.PinText));
        Assert.Equal(1, BaselineRunPins.IndexOfPin(steps, "2"));
        Assert.Equal(0, BaselineRunPins.IndexOfPin(steps, "1"));
        Assert.Equal(3, BaselineRunPins.IndexOfPin(steps, "12v"));
        Assert.Equal(-1, BaselineRunPins.IndexOfPin(steps, "3"));
        Assert.Equal(-1, BaselineRunPins.IndexOfPin(steps, ""));
    }

    // ###########################################################################################
    // A BASELINE WITH NO IMAGE YET IS A LINE OF ITS OWN, captured into that very baseline (code review, 2026-11-21: it read "No
    // baseline yet", and its capture went in as a second baseline beside it, which still had none). Each line says the baseline
    // it is of.
    // ###########################################################################################
    [Fact]
    public void A_baseline_with_no_image_is_a_line_of_its_own_and_each_line_says_its_baseline()
    {
        ComponentImageEntry[] baselines = [Baseline("3", "1Y", "Scope baseline/U27_3.png"), Baseline("1", "1A", "")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);

        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Lines([pins[0], pins[1], pins[2]], baselines);

        Assert.Equal([1, -1, 0], lines.Select(line => line.Row));
        Assert.Equal(
            [(true, false), (false, false), (true, true)],
            lines.Select(line => (line.Step.HadBaseline, line.Step.IsUpdate)));
        Assert.Equal(1, BaselineRunPins.Match(lines.Select(line => line.Step).ToList(), baselines)[0]);
    }

    // ###########################################################################################
    // EACH BASELINE ONE LINE'S, FOUND BY ITS FILE FIRST, THEN ITS VERY PIN TEXT (code review, 2026-11-21: two baselines of pin 2
    // with one signal name, "2 [64K]" and "2 [256K]" - a line that lost its file was matched by the pin's NUMBER, the first of
    // them, and its capture replaced the 64K baseline with the 256K screen).
    // ###########################################################################################
    [Fact]
    public void A_line_finds_its_own_baseline_by_file_then_its_very_pin_text_and_never_one_another_line_holds()
    {
        ComponentImageEntry[] before = [Baseline("2 [64K]", "/CAS", "a.png"), Baseline("2 [256K]", "/CAS", "b.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-16", [], null, before);
        List<BaselineRunStep> steps = Steps(pins, before).Where(step => step.HadBaseline).ToList();

        // Both images changed in the pane since: neither file is there - each line still finds its own pin's baseline.
        ComponentImageEntry[] changed = [Baseline("2 [64K]", "/CAS", "a2.png"), Baseline("2 [256K]", "/CAS", "b2.png")];
        Assert.Equal([0, 1], BaselineRunPins.Match(steps, changed));

        // Listed the other way round, still each its own.
        Assert.Equal([1, 0], BaselineRunPins.Match(steps, [changed[1], changed[0]]));

        // The 256K baseline captured, then taken back by an "Undo": the line is no longer captured, and finds the baseline it
        // started from - not the 64K one.
        steps[1].Captured("b-captured.png");
        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow(steps, pins, before);

        Assert.Equal(("b.png", false), (steps[1].File, steps[1].IsCaptured));
        Assert.Equal([0, 1], lines.Where(line => line.Step.HadBaseline).Select(line => line.Row));
        Assert.Same(steps[1], lines.Single(line => line.Row == 1).Step);
    }

    // ###########################################################################################
    // A CAPTURE THE DRAFT NO LONGER HAS IS NO LONGER CAPTURED (code review, 2026-11-21: an "Undo" of the capture that made pin 5's
    // baseline left its line captured, counted and framed on the case): the line is the new line it was before it, the very line -
    // and a "Redo" makes the baseline its own once more. Captured again after the "Undo", it is the new capture's.
    // ###########################################################################################
    [Fact]
    public void A_capture_the_draft_no_longer_has_is_its_new_line_again()
    {
        ComponentImageEntry[] baselines = [Baseline("1", "1A", "Scope baseline/U27_1.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);
        List<BaselineRunStep> steps = Steps(pins, baselines).ToList();
        BaselineRunStep pin5 = steps[4];

        pin5.Captured("Scope baseline/U27_5.png");

        // In the draft: held by its baseline.
        ComponentImageEntry[] with = [.. baselines, Baseline("5", "2A", "Scope baseline/U27_5.png")];
        IReadOnlyList<BaselineRunLine> captured = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, with), with);
        Assert.True(pin5.IsCaptured);
        Assert.Equal(1, captured.Single(line => ReferenceEquals(line.Step, pin5)).Row);

        // Taken back by an "Undo".
        IReadOnlyList<BaselineRunLine> undone = BaselineRunPins.Follow(steps, pins, baselines);
        Assert.Equal((false, ""), (pin5.IsCaptured, pin5.File));
        Assert.Equal(-1, undone.Single(line => ReferenceEquals(line.Step, pin5)).Row);
        Assert.Equal(14, undone.Count);
        Assert.False(pin5.FollowCaptured(new HashSet<string>(StringComparer.Ordinal) { "Scope baseline/U27_1.png" }));

        // A "Redo" brings it back: captured again, held by its baseline (code review, 2026-11-21).
        IReadOnlyList<BaselineRunLine> redone = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, with), with);
        Assert.Equal((true, "Scope baseline/U27_5.png"), (pin5.IsCaptured, pin5.File));
        Assert.Equal(1, redone.Single(line => ReferenceEquals(line.Step, pin5)).Row);

        // Undone, then captured again: the new capture's baseline.
        BaselineRunPins.Follow(steps, pins, baselines);
        pin5.Captured("Scope baseline/U27_5_b.png");
        ComponentImageEntry[] again = [.. baselines, Baseline("5", "2A", "Scope baseline/U27_5_b.png")];
        IReadOnlyList<BaselineRunLine> recaptured = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, again), again);
        Assert.Equal((true, "Scope baseline/U27_5_b.png"), (pin5.IsCaptured, pin5.File));
        Assert.Equal(1, recaptured.Single(line => ReferenceEquals(line.Step, pin5)).Row);
    }

    // ###########################################################################################
    // A BASELINE'S PIN WRITTEN OTHERWISE IN THE PANE IS THE LINE'S PIN TEXT (code review, 2026-11-22: "3" made "3 [running]" kept its
    // old spelling in the window's heading and in the names of new captures) - the very line, found by its file.
    // ###########################################################################################
    [Fact]
    public void A_baselines_pin_written_otherwise_is_the_lines_pin_text()
    {
        ComponentImageEntry[] started = [Baseline("3", "1Y", "Scope baseline/U27_3.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, started);
        List<BaselineRunStep> steps = Steps(pins, started).ToList();
        BaselineRunStep pin3 = steps.Single(step => step.HadBaseline);

        ComponentImageEntry[] written = [Baseline("3 [running]", "1Y", "Scope baseline/U27_3.png")];
        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, written), written);

        Assert.Same(pin3, lines.Single(line => line.Row == 0).Step);
        Assert.Equal("3 [running]", pin3.PinText);
    }

    // ###########################################################################################
    // CAPTURED TWICE, ONE "UNDO" LEAVES IT CAPTURED AS THE FIRST (code review, 2026-11-22: the line read as never captured though its
    // baseline held the first capture - its check gone, the count down). A "Redo" makes it the second again; undone back past both,
    // it is the line it was before the window.
    // ###########################################################################################
    [Fact]
    public void Captured_twice_an_undo_of_the_second_leaves_it_captured_as_the_first()
    {
        ComponentImageEntry[] started = [Baseline("1", "1A", "Scope baseline/U27_1.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, started);
        List<BaselineRunStep> steps = Steps(pins, started).ToList();
        BaselineRunStep pin1 = steps[0];

        pin1.Captured("Scope baseline/U27_1_1A.png");
        pin1.Captured("Scope baseline/U27_1_1A_2.png");

        ComponentImageEntry[] Holding(string file) => [Baseline("1", "1A", file)];

        // The second taken back by an "Undo": the baseline holds the first - captured, as it.
        IReadOnlyList<BaselineRunLine> undone = BaselineRunPins.Follow(steps, pins, Holding("Scope baseline/U27_1_1A.png"));
        Assert.Equal((true, "Scope baseline/U27_1_1A.png"), (pin1.IsCaptured, pin1.File));
        Assert.Equal(0, undone.Single(line => ReferenceEquals(line.Step, pin1)).Row);

        // A "Redo": the second again.
        BaselineRunPins.Follow(steps, pins, Holding("Scope baseline/U27_1_1A_2.png"));
        Assert.Equal((true, "Scope baseline/U27_1_1A_2.png"), (pin1.IsCaptured, pin1.File));

        // Undone back past both: the baseline the window started from, nothing captured - and a "Redo" makes it the first again.
        BaselineRunPins.Follow(steps, pins, started);
        Assert.Equal((false, "Scope baseline/U27_1.png"), (pin1.IsCaptured, pin1.File));

        BaselineRunPins.Follow(steps, pins, Holding("Scope baseline/U27_1_1A.png"));
        Assert.Equal((true, "Scope baseline/U27_1_1A.png"), (pin1.IsCaptured, pin1.File));
    }

    // ###########################################################################################
    // A BASELINE NO LINE HOLDS GETS ONE (code review, 2026-11-21: one added, or given another pin, in the pane while the window was
    // open had no line, and its "Capture again" did nothing): in its pin's place, in place of that pin's new line with nothing
    // captured - picked as that line was. Every other line is the very line it was, its pick kept.
    // ###########################################################################################
    [Fact]
    public void A_baseline_added_gets_its_line_in_place_of_its_pins_empty_new_line_picked_as_that_was()
    {
        ComponentImageEntry[] baselines = [Baseline("1", "1A", "Scope baseline/U27_1.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);
        List<BaselineRunStep> steps = Steps(pins, baselines).ToList();
        steps[4].IsPicked = true;
        steps[0].IsPicked = true;

        ComponentImageEntry[] added = [.. baselines, Baseline("5", "2A", "Scope baseline/U27_5.png")];
        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, added), added);

        Assert.Equal(14, lines.Count);
        BaselineRunLine pin5 = lines[4];
        Assert.Equal(("5", "2A", "Scope baseline/U27_5.png", 1, true, true), (pin5.Step.PinText, pin5.Step.Name, pin5.Step.File, pin5.Row, pin5.Step.HadBaseline, pin5.Step.IsPicked));
        Assert.DoesNotContain(lines, line => ReferenceEquals(line.Step, steps[4]));

        // The rest are the lines they were.
        Assert.All(lines.Where(line => line.Step.PinText != "5"), line => Assert.Contains(line.Step, steps));
        Assert.True(lines[0].Step.IsPicked);
        Assert.False(lines[1].Step.IsPicked);
    }

    // ###########################################################################################
    // A LINE OF A BASELINE GONE GOES - its pin back to a new line - captured in this window or not: a capture is in the draft as it is
    // taken (owner request, 2026-12-06), so a baseline deleted in the pane takes it with it. A line of a pin the window no longer
    // lists goes too.
    // ###########################################################################################
    [Fact]
    public void A_line_of_a_baseline_gone_goes_captured_or_not()
    {
        ComponentImageEntry[] baselines = [Baseline("1", "1A", "Scope baseline/U27_1.png"), Baseline("3", "1Y", "Scope baseline/U27_3.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);
        List<BaselineRunStep> steps = Steps(pins, baselines).ToList();
        BaselineRunStep pin3 = steps[2];

        ComponentImageEntry[] without = [baselines[0]];
        IReadOnlyList<BaselineRunPin> pinsNow = BaselineRunPins.Of("DIP-14", Pinout, null, without);

        // Nothing captured: pin 3 a new line again.
        IReadOnlyList<BaselineRunLine> gone = BaselineRunPins.Follow(steps, pinsNow, without);
        Assert.Equal(14, gone.Count);
        Assert.DoesNotContain(gone, line => ReferenceEquals(line.Step, pin3));
        Assert.Equal(("3", "1Y", false, -1), (gone[2].Step.PinText, gone[2].Step.Name, gone[2].Step.HadBaseline, gone[2].Row));

        // Captured, then its baseline deleted in the pane: the capture went with it, and pin 3 is a new line again.
        pin3.Captured("Scope baseline/U27_3_1Y.png");
        IReadOnlyList<BaselineRunLine> deleted = BaselineRunPins.Follow(steps, pinsNow, without);
        Assert.Equal(14, deleted.Count);
        Assert.DoesNotContain(deleted, line => ReferenceEquals(line.Step, pin3));
        Assert.Equal((false, -1), (deleted[2].Step.HadBaseline, deleted[2].Row));
        Assert.False(pin3.IsCaptured);

        // On a pin the window no longer lists - a named one, its baseline gone - it goes too.
        ComponentImageEntry[] named = [Baseline("12V", "Supply", "a.png")];
        IReadOnlyList<BaselineRunPin> namedPins = BaselineRunPins.Of(null, [], null, named);
        List<BaselineRunStep> namedSteps = Steps(namedPins, named).ToList();
        namedSteps[0].Captured("b.png");

        Assert.Empty(BaselineRunPins.Follow(namedSteps, [], []));
    }

    // ###########################################################################################
    // A BASELINE GIVEN ANOTHER PIN IN THE PANE IS THAT PIN'S (code review, 2026-11-21: matched by its file, the line kept pin 3 - its
    // label, its place on the case - and a capture of pin 3 went into the baseline that was now pin 4's). Its pin 3 line goes, pin 3
    // a new line again, and pin 4 gets the baseline's line. A baseline renamed keeps its line, saying the name it has now.
    // ###########################################################################################
    [Fact]
    public void A_baseline_given_another_pin_is_that_pins_and_one_renamed_keeps_its_line_under_its_new_name()
    {
        ComponentImageEntry[] baselines = [Baseline("1", "1A", "Scope baseline/U27_1.png"), Baseline("3", "1Y", "Scope baseline/U27_3.png")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, baselines);
        List<BaselineRunStep> steps = Steps(pins, baselines);
        BaselineRunStep pin1 = steps[0];
        BaselineRunStep pin3 = steps[2];

        ComponentImageEntry[] now = [Baseline("1", "A1", "Scope baseline/U27_1.png"), Baseline("4", "1Y", "Scope baseline/U27_3.png")];
        Assert.Equal([0, -1], BaselineRunPins.Match([pin1, pin3], now));

        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow(steps, BaselineRunPins.Of("DIP-14", Pinout, null, now), now);

        Assert.Equal(14, lines.Count);
        Assert.Same(pin1, lines[0].Step);
        Assert.Equal("A1", pin1.Name);
        Assert.DoesNotContain(lines, line => ReferenceEquals(line.Step, pin3));
        Assert.Equal(("3", -1, false), (lines[2].Step.PinText, lines[2].Row, lines[2].Step.HadBaseline));
        Assert.Equal(("4", 1, "Scope baseline/U27_3.png"), (lines[3].Step.PinText, lines[3].Row, lines[3].Step.File));
    }

    // ###########################################################################################
    // A BASELINE WITH NO IMAGE, RENAMED IN THE PANE, IS STILL ITS LINE'S (code review, 2026-11-21): it has no file to be known by,
    // and a capture of it went in as a second baseline beside it. The only one with no image of its pin left is it - two such, and
    // neither is guessed.
    // ###########################################################################################
    [Fact]
    public void A_baseline_with_no_image_renamed_is_still_its_lines_while_it_is_the_only_one_of_its_pin()
    {
        ComponentImageEntry[] before = [Baseline("3", "PA1", "")];
        IReadOnlyList<BaselineRunPin> pins = BaselineRunPins.Of("DIP-14", Pinout, null, before);
        BaselineRunStep step = Steps(pins, before)[2];

        Assert.Equal([0], BaselineRunPins.Match([step], [Baseline("3", "PA1 out", "")]));

        IReadOnlyList<BaselineRunLine> lines = BaselineRunPins.Follow([step], pins, [Baseline("3", "PA1 out", "")]);
        Assert.Same(step, lines[2].Step);
        Assert.Equal((0, "PA1 out"), (lines[2].Row, step.Name));

        // Renamed again, beside another with no image: neither is guessed.
        Assert.Equal([-1], BaselineRunPins.Match([step], [Baseline("3", "PA1 in", ""), Baseline("3", "PA2", "")]));
    }
}
