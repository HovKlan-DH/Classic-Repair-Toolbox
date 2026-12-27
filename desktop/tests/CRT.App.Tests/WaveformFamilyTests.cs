using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// WHAT EVERY WAY OF READING A SCOPE'S ANSWERS KEEPS (WaveformFamily; owner request, 2026-12-20: "I do want to support all scopes
// in the list"), whichever maker it is of - asked of EVERY family CRT knows (WaveformFamilies.Known), so that one added later is
// held to it without a test of its own being remembered:
//
//   - it is found by its name, and no two share one - the name is what a model stores;
//   - its own commands, filled into a model, are every command it cannot do without - or choosing it in the editor would leave a
//     model "Test deep capture" refuses to start on;
//   - filling never changes a value somebody typed;
//   - a value it asks is questions, each asked on its own and the answers joined for the family to read.
//
// What each maker's scope ANSWERS, and how that is read, is its own test file's (KeysightFamilyTests, SiglentFamilyTests, ...).
// ###########################################################################################
public sealed class WaveformFamilyTests
{
    public static TheoryData<string> Families()
    {
        var families = new TheoryData<string>();
        foreach (WaveformFamily family in WaveformFamilies.Known)
        {
            families.Add(family.Name);
        }

        return families;
    }

    [Fact]
    public void No_two_families_share_a_name_and_rigols_is_the_first()
    {
        Assert.Equal(WaveformFamilies.Known.Count, WaveformFamilies.All.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.Equal(WaveformFamilies.RigolDs, WaveformFamilies.All[0]);
        Assert.All(WaveformFamilies.Known, family => Assert.False(string.IsNullOrWhiteSpace(family.Makers)));
    }

    [Theory]
    [MemberData(nameof(Families))]
    public void A_family_is_found_by_its_name_whatever_its_capitals_and_the_spaces_round_it(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;

        Assert.Same(family, WaveformFamilies.FamilyOf($"  {name.ToUpperInvariant()} "));
        Assert.Same(family, WaveformFamilies.Of(name.ToLowerInvariant()));
        Assert.Equal(name, WaveformFamilies.Find(name.ToLowerInvariant()));
        Assert.Same(family, ScopeCommands.Of(new MainDocument.OscilloscopeRow { WaveformReading = name }).Family);
        Assert.Equal(family.BytesPerPoint, WaveformFamilies.BytesPerPointOf(name));
        Assert.Equal(name, family.ToString());
    }

    // A model that names no family, or one this CRT does not know (a later CRT's), is read as answers come - Rigol's way, which
    // every model was read by before the families came.
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Tektronix")]
    public void A_name_crt_does_not_know_is_no_family_and_read_as_answers_come(string? name)
    {
        Assert.Null(WaveformFamilies.FamilyOf(name));
        Assert.Null(WaveformFamilies.Find(name));
        Assert.Same(RigolDsFamily.Instance, WaveformFamilies.Of(name));
    }

    [Theory]
    [MemberData(nameof(Families))]
    public void A_model_filled_with_a_familys_commands_has_every_command_the_family_cannot_do_without(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;
        ScopeCommands commands = ScopeCommands.Of(family.Filled(new MainDocument.OscilloscopeRow { WaveformReading = name }));

        Assert.NotEmpty(family.Required);
        Assert.DoesNotContain(family.Required, command => !commands.Has(command));
    }

    // Every command of a family is a value of the model with a box in the editor - one that is none could never be seen, changed
    // or tried there - and is typed without spaces round it.
    [Theory]
    [MemberData(nameof(Families))]
    public void Every_command_of_a_family_is_a_value_of_the_model(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;

        Assert.NotEmpty(family.Commands);

        foreach ((ScopeCommand command, string text) in family.Commands)
        {
            ScopeModelField field = ScopeModelFields.Of(command);

            Assert.Equal(command, field.Command);
            Assert.False(string.IsNullOrWhiteSpace(text), $"{field.Key} is empty");
            Assert.Equal(text.Trim(), text);
            Assert.Null(ScopeModelFields.ProblemOf(field, text));
        }
    }

    [Theory]
    [MemberData(nameof(Families))]
    public void Filling_a_model_leaves_every_value_somebody_typed(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;
        ScopeCommand typed = family.Commands.Keys.First();
        ScopeCommand left = family.Commands.Keys.Last();
        var model = new MainDocument.OscilloscopeRow { WaveformReading = name, Brand = "Mine", SeriesOrModel = "Scope" };
        ScopeModelFields.Of(typed).Set(model, "MY:OWN:COMMAND?");

        MainDocument.OscilloscopeRow filled = family.Filled(model);

        Assert.Equal("MY:OWN:COMMAND?", ScopeModelFields.Of(typed).Get(filled));
        Assert.Equal(family.Commands[left], ScopeModelFields.Of(left).Get(filled));
        Assert.Equal("Mine", filled.Brand);
        Assert.Equal("Scope", filled.SeriesOrModel);

        // The model handed over is not the one changed.
        Assert.Equal(string.Empty, ScopeModelFields.Of(left).Get(model));

        // Filled again, nothing more changes.
        Assert.Equal(OscilloscopeModelValues.Fingerprint(filled), OscilloscopeModelValues.Fingerprint(family.Filled(filled)));
    }

    // ###########################################################################################
    // *** ANOTHER WAY OF READING CHOSEN AFTER ONE TAKES ITS PLACE (code review, 2026-12-23). *** Only empty values were filled, and the way chosen
    // first had left none: a model chosen as Rigol's and then as Siglent's sent a Siglent Rigol's commands. Every value that still holds
    // the first one's own command is the second one's now, emptied where it has none - and what somebody typed stays.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(Families))]
    public void A_way_of_reading_chosen_after_another_takes_the_place_of_its_commands_and_of_nothing_else(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;

        foreach (WaveformFamily before in WaveformFamilies.All.Select(other => WaveformFamilies.FamilyOf(other)!).Where(other => other != family))
        {
            MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(
                before.Filled(new MainDocument.OscilloscopeRow { WaveformReading = name }),
                copy => ScopeModelFields.Of(ScopeCommand.Single).Set(copy, "MY:OWN:SINGle"));

            MainDocument.OscilloscopeRow filled = family.FilledInPlaceOf(before, model, []);

            Assert.Equal("MY:OWN:SINGle", ScopeModelFields.Of(ScopeCommand.Single).Get(filled));
            Assert.All(
                family.Commands.Keys.Union(before.Commands.Keys).Where(command => command != ScopeCommand.Single),
                command => Assert.Equal(family.Commands.GetValueOrDefault(command, string.Empty), ScopeModelFields.Of(command).Get(filled)));
        }
    }

    // ###########################################################################################
    // *** A MAKER'S COMMAND IS THE SAME ONE IN ANY CAPITALS (code review, 2026-12-23). *** The published models write ":SINGLE" where the maker's
    // own list has ":SINGle", so a model copied from one kept it as if it had been typed. And a published model may have another command
    // of its maker's in a value's place ("*CLS"): it is that maker's too, typed by nobody.
    // ###########################################################################################
    [Fact]
    public void An_earlier_makers_command_is_known_in_other_capitals_and_as_a_published_model_has_it()
    {
        var published = new MainDocument.OscilloscopeRow { WaveformReading = WaveformFamilies.RigolDs, ClearStatistics = ":CLEAR" };
        var model = new MainDocument.OscilloscopeRow
        {
            WaveformReading = SiglentFamily.FamilyName, Single = ":SINGLE", ClearStatistics = ":CLEAR", QueryTriggerMode = ":MY:OWN?",
        };

        MainDocument.OscilloscopeRow filled = SiglentFamily.Instance.FilledInPlaceOf(RigolDsFamily.Instance, model, [published]);

        Assert.Equal(SiglentFamily.Instance.Commands[ScopeCommand.Single], filled.Single);
        Assert.Equal(SiglentFamily.Instance.Commands[ScopeCommand.ClearStatistics], filled.ClearStatistics);
        Assert.Equal(":MY:OWN?", filled.QueryTriggerMode);
    }

    // ###########################################################################################
    // *** A MODEL THAT NAMES NO WAY OF READING (code review, 2026-12-23) *** - "No deep capture" picked, and CRT closed since - says nothing of which
    // maker its boxes were filled by: a command that is any known maker's, and not this one's, was typed by nobody. One that is this
    // maker's stays as it is written.
    // ###########################################################################################
    [Fact]
    public void With_no_way_of_reading_named_any_other_makers_command_is_taken_for_one_nobody_typed()
    {
        MainDocument.OscilloscopeRow model = OscilloscopeModelRules.With(
            RigolDsFamily.Instance.Filled(new MainDocument.OscilloscopeRow()),
            copy =>
            {
                copy.QueryTimeDiv = ":TIMEBASE:SCALE?";
                copy.QueryVoltsDiv = ":MY:OWN?";
            });

        MainDocument.OscilloscopeRow filled = SiglentFamily.Instance.FilledInPlaceOf(null, model, []);

        Assert.Equal(SiglentFamily.Instance.Commands[ScopeCommand.QueryTriggerSweep], filled.QueryTriggerSweep);
        Assert.Equal(string.Empty, filled.QueryCounterSource ?? string.Empty);
        Assert.Equal(":TIMEBASE:SCALE?", filled.QueryTimeDiv);
        Assert.Equal(":MY:OWN?", filled.QueryVoltsDiv);
    }

    // ###########################################################################################
    // *** NO MAKER'S LIST LACKS A COMMAND THE KEYS, SYNCHRONIZING OR A SCREEN CAPTURE SENDS (code review, 2026-12-23). *** Another maker chosen
    // empties what the new one has no command for - and Keysight's list only lacked its "Screen picture", so the next capture of one
    // ended the oscilloscope's session.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(Families))]
    public void A_familys_commands_hold_every_command_of_the_oscilloscope_part(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;

        Assert.Empty(ScopeModelFields.All
            .Where(field => field.Kind == ScopeModelFieldKind.Command && !family.Commands.ContainsKey(field.Command!.Value))
            .Select(field => field.Key));
    }

    // A family's own questions are questions as the family splits them: each one's name ends in "?" - what follows it is what it
    // asks about ("C1:WAVEFORM? DAT2").
    [Theory]
    [MemberData(nameof(Families))]
    public void A_familys_question_is_one_or_more_questions(string name)
    {
        WaveformFamily family = WaveformFamilies.FamilyOf(name)!;

        foreach ((ScopeCommand command, string text) in family.Commands)
        {
            ScopeModelField field = ScopeModelFields.Of(command);

            if (!field.Key.StartsWith("query", StringComparison.Ordinal))
            {
                continue;
            }

            IReadOnlyList<string> questions = family.QuestionsOf(text);

            Assert.NotEmpty(questions);
            Assert.All(questions, question => Assert.EndsWith("?", question.Trim().Split(' ')[0], StringComparison.Ordinal));
        }
    }

    // ###########################################################################################
    // SCPI's own rule: a ";" ends a command only where the next one starts at the root again, with ":" or "*" - which is how every
    // maker but Siglent's older series writes a second command. A ";" anywhere else is part of the command.
    // ###########################################################################################
    [Theory]
    [InlineData(":OPERegister:CONDition?;:TER?;:TRIGger:SWEep?", new[] { ":OPERegister:CONDition?", ":TER?", ":TRIGger:SWEep?" })]
    [InlineData("STATus:OPERation:CONDition?;:TRIGger:MODE?", new[] { "STATus:OPERation:CONDition?", ":TRIGger:MODE?" })]
    [InlineData("*ESR?;*OPC?", new[] { "*ESR?", "*OPC?" })]
    [InlineData(":TRIGger:STATus?", new[] { ":TRIGger:STATus?" })]
    [InlineData("A?;B?", new[] { "A?;B?" })]
    [InlineData("", new string[0])]
    public void A_values_questions_are_split_where_the_next_starts_at_the_root(string value, string[] questions)
    {
        Assert.Equal(questions, RigolDsFamily.Instance.QuestionsOf(value));
        Assert.Equal(questions, KeysightFamily.Instance.QuestionsOf(value));
    }

    // Siglent's older commands start with no colon, so theirs are split at every ";".
    [Fact]
    public void The_older_siglent_series_split_at_every_semicolon()
    {
        Assert.Equal(
            ["SAMPLE_NUM? C1", "SAMPLE_RATE?", "C1:VOLT_DIV?"],
            SiglentOlderFamily.Instance.QuestionsOf("SAMPLE_NUM? C1; SAMPLE_RATE?;C1:VOLT_DIV?;"));
        Assert.Empty(SiglentOlderFamily.Instance.QuestionsOf(string.Empty));
    }

    [Fact]
    public async Task Each_question_of_a_value_is_asked_on_its_own_and_the_answers_are_joined_in_its_order()
    {
        var model = new MainDocument.OscilloscopeRow();
        ScopeModelFields.Of(ScopeCommand.QueryMemoryDepth).Set(model, ":FIRST?;:SECOND?");
        var scope = new AnsweringScope(question => question == ":FIRST?" ? " 1 " : "2");
        ScopeCommands commands = ScopeCommands.Of(model);

        string answer = await commands.AskAsync(scope, ScopeCommand.QueryMemoryDepth, CancellationToken.None);

        Assert.Equal("1;2", answer);
        Assert.Equal([":FIRST?", ":SECOND?"], scope.Sent);
    }

    // An empty line sent leaves a scope with nothing to answer, and CRT waiting for it until the session is given up.
    [Fact]
    public async Task Nothing_is_sent_for_a_question_the_model_has_no_command_for()
    {
        var scope = new AnsweringScope(_ => "unexpected");
        ScopeCommands commands = ScopeCommands.Of(new MainDocument.OscilloscopeRow());

        Assert.Equal(string.Empty, await commands.AskAsync(scope, ScopeCommand.QueryMemoryDepth, CancellationToken.None));
        Assert.Empty(scope.Sent);
    }

    // ###########################################################################################
    // WHETHER A CAPTURE SETS THE MEMORY DEPTH (ScopeCommands.SetsDepth): never on a scope that picks it by itself (Keysight), always
    // where the family cannot do without the commands - a model lacking them is then told to fill them in - and, where the family
    // can do without them (Siglent's older series, some of which have none), only with both.
    // ###########################################################################################
    [Fact]
    public void A_capture_sets_the_depth_where_the_family_and_the_model_can()
    {
        static MainDocument.OscilloscopeRow Without(WaveformFamily family, params ScopeCommand[] commands) =>
            OscilloscopeModelRules.With(family.Filled(new MainDocument.OscilloscopeRow { WaveformReading = family.Name }), model =>
            {
                foreach (ScopeCommand command in commands)
                {
                    ScopeModelFields.Of(command).Set(model, string.Empty);
                }
            });

        Assert.True(ScopeCommands.Of(Without(RigolDsFamily.Instance)).SetsDepth);
        Assert.True(ScopeCommands.Of(Without(RigolDsFamily.Instance, ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth)).SetsDepth);

        Assert.False(ScopeCommands.Of(Without(KeysightFamily.Instance)).SetsDepth);

        Assert.True(ScopeCommands.Of(Without(SiglentOlderFamily.Instance)).SetsDepth);
        Assert.False(ScopeCommands.Of(Without(SiglentOlderFamily.Instance, ScopeCommand.SetMemoryDepth)).SetsDepth);
        Assert.False(ScopeCommands.Of(Without(SiglentOlderFamily.Instance, ScopeCommand.QueryMemoryDepth)).SetsDepth);
        Assert.False(ScopeCommands.Of(Without(SiglentOlderFamily.Instance, ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth)).SetsDepth);
    }

    // "Waveform from memory" says how many points to send on a scope that is told so (Keysight), where "{0}" stands - and is the
    // plain command it always was on one that is not, never with the number after it.
    [Fact]
    public void Waveform_from_memory_takes_the_points_asked_for_only_where_it_has_a_place_for_them()
    {
        ScopeCommands keysight = ScopeCommands.Of(KeysightFamily.Instance.Filled(new MainDocument.OscilloscopeRow()));
        ScopeCommands rigol = ScopeCommands.Of(RigolDsFamily.Instance.Filled(new MainDocument.OscilloscopeRow()));

        Assert.Contains("{0}", keysight[ScopeCommand.WaveformFromMemory], StringComparison.Ordinal);
        Assert.Equal(
            keysight[ScopeCommand.WaveformFromMemory].Replace("{0}", "70000", StringComparison.Ordinal),
            keysight.WaveformFromMemory("70000"));
        Assert.EndsWith(" 70000", keysight.WaveformFromMemory("70000"), StringComparison.Ordinal);

        Assert.DoesNotContain("{0}", rigol[ScopeCommand.WaveformFromMemory], StringComparison.Ordinal);
        Assert.Equal(rigol[ScopeCommand.WaveformFromMemory], rigol.WaveformFromMemory("70000"));
    }

    // A scope that only answers lines, and notes what it was asked.
    private sealed class AnsweringScope(Func<string, string> answer) : IScopeClient
    {
        public List<string> Sent { get; } = [];

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            return Task.FromResult(answer(commandText));
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            return Task.FromResult(Array.Empty<byte>());
        }
    }
}
