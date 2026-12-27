using System.Reflection;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The values the Oscilloscope tab's model editor shows (ScopeModelFields): every value of a main
// file's oscilloscope entry but its name, each read and written where the main file keeps it, and
// the settings CRT could not use told apart from what is the scope's business.
public sealed class ScopeModelFieldsTests
{
    // A value the main file gains must get a box in the editor - or a decision that it has none.
    [Fact]
    public void Every_value_of_an_oscilloscope_entry_but_its_name_has_a_field()
    {
        string[] values = typeof(MainDocument.OscilloscopeRow)
            .GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.PropertyType == typeof(string))
            .Select(property => property.Name)
            .Where(name => name is not (nameof(MainDocument.OscilloscopeRow.Brand) or nameof(MainDocument.OscilloscopeRow.SeriesOrModel)))
            .ToArray();

        Assert.Equal(values.Length, ScopeModelFields.All.Count);

        // Each field writes ITS value and reads it back - no two share a property.
        foreach (ScopeModelField field in ScopeModelFields.All)
        {
            var row = new MainDocument.OscilloscopeRow();
            field.Set(row, "value of " + field.Key);

            Assert.Equal("value of " + field.Key, field.Get(row));

            string[] set = values.Where(name => (string?)typeof(MainDocument.OscilloscopeRow).GetProperty(name)!.GetValue(row) == "value of " + field.Key).ToArray();
            Assert.Single(set);
        }
    }

    // The key is the main file's own name for the value, so a field is found by what the file says.
    [Fact]
    public void A_field_s_key_is_the_main_file_s_name_for_its_value()
    {
        foreach (ScopeModelField field in ScopeModelFields.All)
        {
            var row = new MainDocument.OscilloscopeRow();
            field.Set(row, "x");

            PropertyInfo written = typeof(MainDocument.OscilloscopeRow)
                .GetProperties()
                .Single(property => property.PropertyType == typeof(string) && (string?)property.GetValue(row) == "x");

            Assert.Equal(field.Key, written.GetCustomAttribute<System.Text.Json.Serialization.JsonPropertyNameAttribute>()!.Name);
        }
    }

    // Which channel the trigger looks at: commands only a deep capture sends, standing with the trigger types they go with.
    private static readonly ScopeCommand[] TriggerChannel =
    [
        ScopeCommand.QueryEdgeTriggerSource, ScopeCommand.EdgeTriggerOnChannel1, ScopeCommand.QueryPulseTriggerSource, ScopeCommand.PulseTriggerOnChannel1,
    ];

    // ###########################################################################################
    // Every command a model sends is one of its values, with "Try it" (owner request, 2026-12-04: "do not use any builtin commands") - and
    // every one ONLY a deep capture sends is in its part of the editor (owner request, 2026-12-05: "the "normal" scope commands are at top
    // ... only a few hardcore wants to tackle the commands for the deep scan"; asked, "Into Deep capture"): forcing a trigger, what it
    // triggers on and on which channel under "Trigger commands", the rest under "Capture commands".
    // ###########################################################################################
    [Fact]
    public void Every_command_has_one_field_with_Try_it_and_a_deep_capture_s_alone_are_in_its_part()
    {
        ScopeCommand[] trigger = [ScopeCommand.ForceTrigger, .. ScopeTriggerTypes.All, .. TriggerChannel];

        foreach (ScopeCommand command in Enum.GetValues<ScopeCommand>())
        {
            ScopeModelFieldKind expected = trigger.Contains(command) ? ScopeModelFieldKind.DeepCaptureTrigger
                : DeepCaptureCommands.All.Contains(command) ? ScopeModelFieldKind.DeepCaptureCommand
                : ScopeModelFieldKind.Command;
            Assert.Equal(expected, ScopeModelFields.Of(command).Kind);
        }

        Assert.Equal(trigger, ScopeModelFields.All.Where(field => field.Kind == ScopeModelFieldKind.DeepCaptureTrigger).Select(field => field.Command!.Value));
        Assert.Equal(Enum.GetValues<ScopeCommand>().Length, ScopeModelFields.All.Count(field => field.Command is not null));

        // The commands left in the scope's part are those every published model has: what the keys, synchronizing and a screen capture send.
        Assert.Equal(16, ScopeModelFields.All.Count(field => field.Kind == ScopeModelFieldKind.Command));
    }

    // The values come part by part and heading by heading, in the editor's order: each kind once, together, the scope's part first.
    [Fact]
    public void The_values_come_in_their_parts_each_kind_together()
    {
        ScopeModelFieldKind[] kinds = ScopeModelFields.All.Select(field => field.Kind).ToArray();
        int changes = kinds.Zip(kinds.Skip(1)).Count(pair => pair.First != pair.Second);

        Assert.Equal(Enum.GetValues<ScopeModelFieldKind>(), kinds.Distinct());
        Assert.Equal(Enum.GetValues<ScopeModelFieldKind>().Length - 1, changes);
        Assert.Equal(
            [ScopeModelFields.ScopeGroup, ScopeModelFields.DeepCaptureGroup],
            kinds.Select(ScopeModelFields.GroupOf).Distinct());
        Assert.Equal(
            [ScopeModelFieldKind.Setting, ScopeModelFieldKind.Command, ScopeModelFieldKind.StepList],
            Enum.GetValues<ScopeModelFieldKind>().Where(kind => ScopeModelFields.GroupOf(kind) == ScopeModelFields.ScopeGroup));
    }

    [Theory]
    [InlineData("5025", null)]
    [InlineData("1", null)]
    [InlineData("65535", null)]
    [InlineData("0", ScopeModelFields.PortProblem)]
    [InlineData("65536", ScopeModelFields.PortProblem)]
    [InlineData("50x5", ScopeModelFields.PortProblem)]
    [InlineData("", ScopeModelFields.PortProblem)]
    public void A_network_port_is_a_number_from_1_to_65535(string value, string? problem)
    {
        ScopeModelField port = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.PortKey);

        Assert.Equal(problem, ScopeModelFields.ProblemOf(port, value));
        Assert.True(ScopeModelFields.IsHeldBackWhenWrong(port));
    }

    // Empty is the tab's own 250 ms (ReadOscilloscopeSelectionInputs).
    [Theory]
    [InlineData("", null)]
    [InlineData("100ms", null)]
    [InlineData("1s", null)]
    [InlineData("100", ScopeModelFields.WaitProblem)]
    [InlineData("soon", ScopeModelFields.WaitProblem)]
    public void The_wait_between_commands_is_a_time_with_its_unit(string value, string? problem)
    {
        ScopeModelField wait = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.WaitKey);

        Assert.Equal(problem, ScopeModelFields.ProblemOf(wait, value));
    }

    // A list of steps is saved anyway - the steps CRT can read still work - and the ones it cannot
    // are named, so the user can find them.
    [Fact]
    public void A_list_of_steps_names_the_steps_CRT_cannot_read()
    {
        ScopeModelField time = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.TimeStepsKey);
        ScopeModelField volts = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.VoltsStepsKey);

        Assert.Null(ScopeModelFields.ProblemOf(time, "1us, 2us,5us"));
        Assert.Null(ScopeModelFields.ProblemOf(volts, "500mV,1V,2V"));
        Assert.Equal(ScopeModelFields.NoSteps, ScopeModelFields.ProblemOf(time, " "));

        string? problem = ScopeModelFields.ProblemOf(time, "1us,2,5 parsecs");
        Assert.Contains("\"2\"", problem);
        Assert.Contains("\"5 parsecs\"", problem);
        Assert.DoesNotContain("\"1us\"", problem);

        Assert.Contains("\"1V0\"", ScopeModelFields.ProblemOf(volts, "1V0,2V"));
        Assert.False(ScopeModelFields.IsHeldBackWhenWrong(time));
    }

    // A deep capture's values may be empty - "Test deep capture" says what it needs - but typed, they must read; they are
    // saved anyway, as a list of steps is.
    [Theory]
    [InlineData(ScopeModelFields.FamilyKey, "Rigol DS", null)]
    [InlineData(ScopeModelFields.FamilyKey, "keysight infiniivision", null)]
    [InlineData(ScopeModelFields.DepthsKey, "14k,1.4M", null)]
    [InlineData(ScopeModelFields.DivisionsDownKey, "10", null)]
    [InlineData(ScopeModelFields.DivisionsDownKey, "many", ScopeModelNumbers.DivisionsDownProblem)]
    [InlineData(ScopeModelFields.SampleRateKey, "2GSa/s", null)]
    [InlineData(ScopeModelFields.SampleRateKey, "fast", ScopeModelNumbers.SampleRateProblem)]
    [InlineData(ScopeModelFields.PointsPerReadKey, "250k", null)]
    [InlineData(ScopeModelFields.PointsPerReadKey, "a few", ScopeModelNumbers.PointsProblem)]
    public void A_deep_capture_s_value_may_be_empty_but_typed_must_read(string key, string value, string? problem)
    {
        ScopeModelField field = ScopeModelFields.All.Single(field => field.Key == key);

        Assert.Equal(ScopeModelFieldKind.DeepCapture, field.Kind);
        Assert.Null(ScopeModelFields.ProblemOf(field, ""));
        Assert.Equal(problem, ScopeModelFields.ProblemOf(field, value));
        Assert.False(ScopeModelFields.IsHeldBackWhenWrong(field));
    }

    // A way of reading CRT does not have is said with every one it has - each maker's own (WaveformFamilies), Rigol's first.
    [Fact]
    public void A_way_of_reading_crt_does_not_have_is_said_with_those_it_has()
    {
        ScopeModelField field = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.FamilyKey);

        string problem = ScopeModelFields.ProblemOf(field, "Owon")!;

        Assert.Equal($"CRT has no way of reading \"Owon\" - write one of {string.Join(", ", WaveformFamilies.All)}.", problem);
        Assert.StartsWith("CRT has no way of reading \"Owon\" - write one of Rigol DS, ", problem, StringComparison.Ordinal);
        Assert.Contains(KeysightFamily.FamilyName, problem, StringComparison.Ordinal);
    }

    [Fact]
    public void Memory_depths_name_the_ones_CRT_cannot_read()
    {
        ScopeModelField depths = ScopeModelFields.All.Single(field => field.Key == ScopeModelFields.DepthsKey);

        string? problem = ScopeModelFields.ProblemOf(depths, "14k,lots,1.4M");

        Assert.Contains("\"lots\"", problem);
        Assert.DoesNotContain("\"14k\"", problem);
    }

    // What "Test deep capture" measured on a DS2202A: 14 divisions across, 200 KB/s (2026-12-01).
    private static readonly DeepCaptureMeasured Measured = new(14, 200_000);

    // A model's deep capture is the profile its values make, with what the test measured - none, said why, without them or the
    // commands it sends, each problem naming the boxes it is about.
    [Fact]
    public void A_model_s_deep_capture_is_what_its_values_say()
    {
        var model = OscilloscopeEntry.From(RigolDsCommands.Filled(new MainDocument.OscilloscopeRow
        {
            Brand = "Rigol",
            SeriesOrModel = "DS2000A",
            WaveformReading = "Rigol DS",
            MemoryDepths = "14k,140k,1.4M,14M,56M",
            FastestSampleRate = "2GSa/s",
            PointsPerRead = "250k",
        }));

        DeepMemoryProfile profile = ScopeModelFields.DeepMemoryOf(model, Measured, out IReadOnlyList<DeepValueProblem> problems)!;
        Assert.Empty(problems);
        Assert.Equal((1_400_000L, 14, 200_000d), (profile.PinDepth, profile.ScreenDivisions, profile.ReadBytesPerSecond));

        // Four values, and the commands, said as one line naming each command's box.
        Assert.Null(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(new MainDocument.OscilloscopeRow()), Measured, out problems));
        Assert.Equal(
            [[ScopeModelFields.FamilyKey], [ScopeModelFields.DepthsKey], [ScopeModelFields.SampleRateKey], [ScopeModelFields.PointsPerReadKey]],
            problems.Take(4).Select(problem => problem.Keys));
        Assert.Equal(5, problems.Count);
        Assert.StartsWith("Fill in the commands \"Finished\", ", problems[^1].Text, StringComparison.Ordinal);
        Assert.Equal(
            DeepCaptureCommands.Required.Select(command => ScopeModelFields.Of(command).Key),
            problems[^1].Keys);
    }

    // Its values without a command it cannot do without: no deep capture, and the command named - a model's own word for it.
    [Fact]
    public void A_deep_capture_needs_every_command_it_cannot_do_without()
    {
        MainDocument.OscilloscopeRow values = RigolDsCommands.Filled(new MainDocument.OscilloscopeRow
        {
            WaveformReading = "Rigol DS",
            MemoryDepths = "14k,1.4M",
            FastestSampleRate = "2GSa/s",
            PointsPerRead = "250k",
        });

        MainDocument.OscilloscopeRow withoutDepth = OscilloscopeModelRules.With(values, copy => copy.QueryMemoryDepth = " ");
        Assert.Null(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(withoutDepth), Measured, out IReadOnlyList<DeepValueProblem> problems));
        Assert.Equal("Fill in the command \"Read memory depth\".", problems.Single().Text);
        Assert.Equal([ScopeModelFields.Of(ScopeCommand.QueryMemoryDepth).Key], problems.Single().Keys);

        // Those it does without: forcing a trigger, the pulse, the counter.
        MainDocument.OscilloscopeRow withoutOptional = OscilloscopeModelRules.With(values, copy =>
        {
            copy.ForceTrigger = string.Empty;
            copy.QueryCounterSource = string.Empty;
            copy.QueryPulseTrigger = string.Empty;
        });
        Assert.NotNull(ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(withoutOptional), Measured, out problems));
        Assert.Empty(problems);
    }

    // What a deep capture's values are is not known by heart (owner request, 2026-12-03): each says how it is typed - and what its
    // example says, CRT reads - and where it is found its "Learn more" says. Forcing a trigger is a command as the others since that day,
    // and every command a deep capture sends is a value of its own (owner request, 2026-12-04) - all of them after its values, in its
    // part of the editor (owner request, 2026-12-05).
    [Fact]
    public void A_deep_capture_s_value_says_how_it_is_typed()
    {
        ScopeModelField[] deep = ScopeModelFields.All.Where(field => field.Kind == ScopeModelFieldKind.DeepCapture).ToArray();
        ScopeModelField[] deepTrigger = ScopeModelFields.All.Where(field => field.Kind == ScopeModelFieldKind.DeepCaptureTrigger).ToArray();
        ScopeModelField[] deepCommands = ScopeModelFields.All.Where(field => field.Kind == ScopeModelFieldKind.DeepCaptureCommand).ToArray();

        // Five since 2026-12-05: the divisions across and the read speed are measured by "Test deep capture", no values of a model.
        Assert.Equal(5, deep.Length);
        Assert.Equal([.. deep, .. deepTrigger, .. deepCommands], ScopeModelFields.All.TakeLast(deep.Length + deepTrigger.Length + deepCommands.Length));
        Assert.Equal(DeepCaptureCommands.All.Except(TriggerChannel), deepCommands.Select(field => field.Command!.Value));
        Assert.All(deep, field => Assert.True(field.Key == ScopeModelFields.FamilyKey || field.Example.Length > 0, field.Key));

        foreach (ScopeModelField field in deep)
        {
            foreach (string example in field.Example.Split(" or ", StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                string value = field.Key == ScopeModelFields.DepthsKey ? example.Split(' ')[0] : example.Split(',')[0];
                Assert.Null(ScopeModelFields.ProblemOf(field, value));
            }
        }

        Assert.Equal(ScopeModelFieldKind.DeepCaptureTrigger, ScopeModelFields.Of(ScopeCommand.ForceTrigger).Kind);
        Assert.Equal(ScopeModelFields.ForceTriggerKey, ScopeModelFields.Of(ScopeCommand.ForceTrigger).Key);
    }

    // A command is the scope's business: Try it says whether it works.
    [Fact]
    public void A_command_has_no_problem_CRT_can_tell()
    {
        Assert.Null(ScopeModelFields.ProblemOf(ScopeModelFields.Of(ScopeCommand.Stop), "anything at all"));
        Assert.False(ScopeModelFields.IsHeldBackWhenWrong(ScopeModelFields.Of(ScopeCommand.Stop)));
    }

    // Words a person reads are plain ASCII (CLAUDE.md) - the {0} the help names included.
    [Fact]
    public void The_words_are_plain_ASCII()
    {
        foreach (ScopeModelField field in ScopeModelFields.All)
        {
            Assert.All((field.Label + field.Help + field.Example).ToCharArray(), letter => Assert.True(letter < 128, $"{field.Key}: '{letter}'"));
        }
    }
}

// The anchor of a heading on a GitHub Wiki page (WikiAnchors) - what "Learn more" opens of the "Oscilloscope-model" page.
public sealed class WikiAnchorsTests
{
    [Theory]
    [InlineData("Read pulse width (longer than)", "read-pulse-width-longer-than")]
    [InlineData("X-axis divisions", "x-axis-divisions")]
    [InlineData("Read whether channel 1 is on", "read-whether-channel-1-is-on")]
    [InlineData("Trigger on a high pulse longer than", "trigger-on-a-high-pulse-longer-than")]
    [InlineData("  Deep capture  ", "deep-capture")]
    public void A_heading_s_anchor_is_GitHub_s(string heading, string anchor) => Assert.Equal(anchor, WikiAnchors.Of(heading));

    // Each value's section is its own: no two labels, nor a label, a heading and a part's title, share an anchor.
    [Fact]
    public void Every_value_has_an_anchor_of_its_own()
    {
        string[] anchors = ScopeModelFields.All.Select(field => field.WikiAnchor)
            .Concat(Enum.GetValues<ScopeModelFieldKind>().Select(kind => WikiAnchors.Of(ScopeModelFields.HeadingOf(kind))))
            .Concat([WikiAnchors.Of(ScopeModelFields.ScopeGroup), WikiAnchors.Of(ScopeModelFields.DeepCaptureGroup)])
            .ToArray();

        Assert.Equal(anchors.Length, anchors.Distinct(StringComparer.Ordinal).Count());
        Assert.DoesNotContain(string.Empty, anchors);
    }
}
