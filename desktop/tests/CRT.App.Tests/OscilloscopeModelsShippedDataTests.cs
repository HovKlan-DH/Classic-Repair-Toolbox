using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE OSCILLOSCOPE MODELS AS THEY SHIP - the main file of the installers' data pack (Assets/Data, the live CRT 4.0 tree), which every
// CRT gets through the data sync. Their values are typed in by hand from the makers' programming guides (owner request, 2026-12-20:
// the published models get their deep capture commands, "and it then needs to be validated by a user having this scope"), and
// only "Test deep capture" on a real scope says whether a command is RIGHT - but what can be said without a scope is said here:
//
//   - the file is written as CRT.Data writes it, byte for byte - a hand edit in another layout would "change" again the first
//     time the server writes the file;
//   - every model is one the server would take when sent in (OscilloscopeModelRules.SubmissionProblems);
//   - a model has EVERYTHING a deep capture needs or NOTHING of it - a way of reading its points, its values, and every command
//     "Test deep capture" refuses to start without (ScopeModelFields.DeepMemoryOf); a half-filled model offers a test that can
//     only fail;
//   - a model passes "Test deep capture" on ITS MAKER'S SIMULATED SCOPE when sent BY ITS OWN COMMANDS - a value put under the
//     wrong name, a "?" lost or a command misspelt fails here, not in somebody's hands. Only Rigol's simulated scope answers as a
//     scope was measured to (the owner's DS2202A); the others answer as their programming guides say (KeysightFamily,
//     RohdeSchwarzRtaFamily, RohdeSchwarzMxoFamily, SiglentFamily, SiglentOlderFamily) - what a guide has wrong, or leaves out, only a
//     person with the scope finds.
// ###########################################################################################
public sealed class OscilloscopeModelsShippedDataTests
{
    private static readonly Lazy<string> MainFileText = new(() => File.ReadAllText(MainFilePath(), Encoding.UTF8));

    private static readonly Lazy<MainDocument> Main = new(() => DataTreeJson.ReadMain(MainFileText.Value));

    private static readonly ScopeModelFieldKind[] DeepCaptureKinds =
    [
        ScopeModelFieldKind.DeepCapture, ScopeModelFieldKind.DeepCaptureTrigger, ScopeModelFieldKind.DeepCaptureCommand,
    ];

    // Siglent's models whose converter has more than 8 bits, by their guide (EN11H) and data sheets: their points must be asked for as
    // words of two bytes.
    private static readonly string[] MoreThan8Bits =
        ["SDS800X HD", "SDS1000X HD", "SDS2000X HD", "SDS3000X HD", "SDS6000 Pro", "SDS6000A", "SDS7000A"];

    // What "Test deep capture" would have measured - any will do, as nothing here reads a memory by them.
    private static readonly DeepCaptureMeasured Measured = new(12, 200_000);

    public static TheoryData<string> Models()
    {
        var models = new TheoryData<string>();
        foreach (MainDocument.OscilloscopeRow model in Main.Value.Oscilloscopes)
        {
            models.Add(NameOf(model));
        }

        return models;
    }

    public static TheoryData<string> ModelsWithADeepCapture()
    {
        var models = new TheoryData<string>();
        foreach (MainDocument.OscilloscopeRow model in Main.Value.Oscilloscopes.Where(model => !string.IsNullOrWhiteSpace(model.WaveformReading)))
        {
            models.Add(NameOf(model));
        }

        return models;
    }

    [Fact]
    public void The_main_file_is_written_as_CRT_writes_it()
    {
        Assert.Equal(MainFileText.Value, DataTreeJson.Write(Main.Value));
    }

    // The drop-downs pick a model by its name, so the second of two would never be reached.
    [Fact]
    public void No_two_models_share_a_name()
    {
        string[] names = Main.Value.Oscilloscopes.Select(NameOf).ToArray();

        Assert.Equal(names.Length, names.Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    [Theory]
    [MemberData(nameof(Models))]
    public void A_model_is_one_the_server_would_take(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);

        Assert.Empty(OscilloscopeModelRules.SubmissionProblems(model.Brand, model.SeriesOrModel, OscilloscopeModelValues.Of(model), message: null));
    }

    [Theory]
    [MemberData(nameof(Models))]
    public void A_model_has_everything_a_deep_capture_needs_or_nothing_of_it(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        string[] filled = ScopeModelFields.All
            .Where(field => DeepCaptureKinds.Contains(field.Kind) && field.Get(model).Trim().Length > 0)
            .Select(field => field.Key)
            .ToArray();

        if (string.IsNullOrWhiteSpace(model.WaveformReading))
        {
            Assert.Empty(filled);
            return;
        }

        // Each value typed is one CRT can read, and together they are a deep capture's.
        foreach (ScopeModelField field in ScopeModelFields.All.Where(field => DeepCaptureKinds.Contains(field.Kind)))
        {
            Assert.Null(ScopeModelFields.ProblemOf(field, field.Get(model)));
        }

        DeepMemoryProfile? profile = ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(model), Measured, out IReadOnlyList<DeepValueProblem> problems);

        Assert.Empty(problems.Select(problem => problem.Text));
        Assert.NotNull(profile);
    }

    // ###########################################################################################
    // A command that sets something back takes the scope's own answer where "{0}" stands, and one that asks ends in "?" - the two
    // slips a row typed by hand makes most easily, and neither is seen until a scope is connected.
    //
    // A value may be several questions, each asked on its own as the model's way of reading splits them (Keysight's state is three
    // registers), and a question may say what it asks about after its "?" (Siglent's older series: "C1:WAVEFORM? DAT2") - so it is
    // each question's own NAME that ends in "?". Whether a command takes a value is its maker's to say where the maker's commands
    // have it: "Waveform from memory" is a plain command on a Rigol and says how many points to send on a Keysight.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public void A_command_that_asks_ends_in_a_question_mark_and_one_that_sets_has_its_place_for_the_value(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        WaveformFamily family = ScopeCommands.Of(model).Family;

        foreach (ScopeModelField field in ScopeModelFields.All.Where(field => field.Command is not null && field.Get(model).Trim().Length > 0))
        {
            string text = field.Get(model).Trim();
            bool asks = field.Key.StartsWith("query", StringComparison.Ordinal);
            bool takesAValue = family.Commands.TryGetValue(field.Command!.Value, out string? makers)
                ? makers.Contains("{0}", StringComparison.Ordinal)
                : field.Help.Contains("{0}", StringComparison.Ordinal);
            string[] names = [.. family.QuestionsOf(text).Select(command => command.Trim().Split(' ')[0])];

            Assert.NotEmpty(names);

            if (asks)
            {
                Assert.True(names.All(command => command.EndsWith('?')), $"{field.Key}: \"{text}\" asks nothing");
            }
            else if (field.Kind != ScopeModelFieldKind.Command)
            {
                // The older commands are every published model's own since CRT 2 - only a deep capture's are held to this.
                Assert.False(names.Any(command => command.EndsWith('?')), $"{field.Key}: \"{text}\" asks, where it should set");
            }

            if (field.Kind != ScopeModelFieldKind.Command)
            {
                Assert.True(
                    takesAValue == text.Contains("{0}", StringComparison.Ordinal),
                    $"{field.Key}: \"{text}\" {(takesAValue ? "has no {0} for its value" : "has a {0} nothing fills")}");
            }
        }
    }

    // ###########################################################################################
    // *** EVERY STEP OF A LIST IS ONE CRT READS (second opinion on the commands, 2026-12-23). *** Keysight's and Rohde & Schwarz's volts were
    // "0.5,1,2": a step with no unit is none (ScopeValueMapper), all three were passed over, and the volts per division of a baseline
    // were never set on those five models - without a word, as an empty list is taken for a model that has none. So each step is read,
    // and they stand in order, each once.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(Models))]
    public void Every_step_of_time_and_volts_per_division_is_one_crt_reads(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        OscilloscopeEntry entry = OscilloscopeEntry.From(model);

        AssertSteps(model.TimeDivList, ScopeValueMapper.TimeDivsOf(entry));
        AssertSteps(model.VoltsDivList, ScopeValueMapper.VoltsDivsOf(entry));

        static void AssertSteps(string typed, IReadOnlyList<double> read)
        {
            Assert.Equal(typed.Split(',').Length, read.Count);
            Assert.Equal(read.Order().Distinct(), read);
        }
    }

    // ###########################################################################################
    // *** WHAT A CAPTURE WRITES INTO A BASELINE IS NO SETTING CRT DOES NOT KNOW (code review, 2026-12-23). *** A capture writes the step the
    // oscilloscope is at, and the board's checks warned of "2.5us" and "0.5mV", steps of models CRT itself publishes.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(Models))]
    public void Every_step_a_capture_writes_is_a_setting_the_checks_know(string name)
    {
        OscilloscopeEntry entry = OscilloscopeEntry.From(Named(name));
        ComponentImageEntry[] baselines =
        [
            .. ScopeValueMapper.TimeDivsOf(entry).Select(seconds => new ComponentImageEntry { TimeDiv = BaselineSettingWords.TimeDiv(seconds)! }),
            .. ScopeValueMapper.VoltsDivsOf(entry).Select(volts => new ComponentImageEntry { VoltsDiv = BaselineSettingWords.VoltsDiv(volts)! }),
        ];

        IReadOnlyList<BoardDataProblem> problems = BoardDataChecks.Check(
            new BoardCheckRows([], [], baselines, [], [], [], [], []), files: null, BoardCheckScope.Everything);

        Assert.Empty(problems.Where(problem => problem.Code is "image.time_div" or "image.volts_div").Select(problem => problem.Message));
    }

    // ###########################################################################################
    // *** "RUN" AFTER "SINGLE" RUNS ON (code review, 2026-12-23) *** - on a Siglent, whose single acquisition is a trigger mode, by leaving it.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public async Task A_models_run_leaves_a_newer_siglents_single_mode(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        ScopeCommands commands = ScopeCommands.Of(model);

        if (commands.Family is not SiglentFamily)
        {
            return;
        }

        var siglent = new SimulatedSiglent { TakesOnlyItsGuides = true };
        await siglent.SendAsync(commands[ScopeCommand.Single], CancellationToken.None);
        await siglent.SendAsync(commands[ScopeCommand.Run], CancellationToken.None);

        Assert.True(siglent.Running);
        Assert.Equal("AUTO", siglent.State[":TRIGger:MODE?"]);
    }

    // The command a model of one's own is filled with is the one the published model was given: its display drawn before its picture.
    [Fact]
    public void The_mxos_own_way_of_reading_takes_its_screens_picture_as_the_published_model_does()
    {
        Assert.Equal(Named("Rohde & Schwarz | MXO 4").DumpImage, RohdeSchwarzMxoFamily.Instance.Commands[ScopeCommand.DumpImage]);
    }

    // ###########################################################################################
    // WHAT THE SECOND OPINION FOUND WRONG IN A VALUE (2026-12-23), as the makers' guides and data sheets have it - what no simulated scope
    // tells: the ends of a list, a depth, what clears the measurement statistics, a screen switched on before its picture is taken.
    // ###########################################################################################
    [Theory]
    [InlineData("Rigol | DS1000Z", "5nS", "50S")]
    [InlineData("Rigol | MSO1000Z", "5nS", "50S")]
    [InlineData("Rigol | DHO800", "5nS", "500S")]
    [InlineData("Rigol | DHO900", "2nS", "500S")]
    [InlineData("Rigol | MHO900", "1nS", "500S")]
    [InlineData("Rohde & Schwarz | RTA4000", "1nS", "50S")]
    [InlineData("Siglent | SDS1000CML+", "2.5nS", "50S")]
    [InlineData("Siglent | SDS1000CNL+", "2.5nS", "50S")]
    [InlineData("Siglent | SDS1000DL+", "2.5nS", "50S")]
    [InlineData("Siglent | SDS1000X", "2nS", "50S")]
    [InlineData("Siglent | SDS1000X+", "2nS", "50S")]
    [InlineData("Siglent | SDS1000X-E", "1nS", "100S")]
    [InlineData("Siglent | SDS1202X-E", "1nS", "100S")]
    public void A_models_time_per_division_goes_from_its_shortest_to_its_longest(string name, string shortest, string longest)
    {
        string[] steps = Named(name).TimeDivList.Split(',');

        Assert.Equal(shortest, steps[0]);
        Assert.Equal(longest, steps[^1]);
    }

    [Theory]
    [InlineData("Keysight | InfiniiVision 6000 X", "clearStatistics", ":MEASure:STATistics:RESet")]
    [InlineData("Keysight | InfiniiVision 6000L", "clearStatistics", ":MEASure:STATistics:RESet")]
    [InlineData("Siglent | SDS1000X-E", "clearStatistics", "PASTAT RESET")]
    [InlineData("Siglent | SDS1202X-E", "clearStatistics", "PASTAT RESET")]
    [InlineData("Siglent | SDS800X HD", "clearStatistics", ":MEASure:ADVanced:STATistics:RESet")]
    [InlineData("Siglent | SDS1000DL+", "memoryDepths", "32k")]
    [InlineData("Siglent | SDS1000DL+", "pointsPerRead", "32k")]
    [InlineData("Rohde & Schwarz | MXO 4", "dumpImage", "SYSTem:DISPlay:UPDate ON;:HCOPy:DATA?")]

    // Of more than 8 bits, or set to 10 in their menu: words are taken either way, bytes only at 8 (code review, 2026-12-23).
    [InlineData("Siglent | SDS2000X Plus", "waveformAsBytes", ":WAVeform:WIDTh WORD")]
    [InlineData("Siglent | SDS6000L", "waveformAsBytes", ":WAVeform:WIDTh WORD")]
    public void A_value_is_as_its_makers_guide_has_it(string name, string key, string value)
    {
        Assert.Equal(value, OscilloscopeModelValues.Of(Named(name))[key]);
    }

    // ###########################################################################################
    // *** A COPY OF A PUBLISHED MODEL GIVEN ANOTHER MAKER'S WAY OF READING IS THAT MAKER'S ALL THROUGH (code review, 2026-12-23) *** - as somebody
    // with a scope none of the models is makes theirs. A copied Rigol kept ":SINGLE" and ":TRIGGER:MODE?" for a Siglent - whose sweep
    // that asks - and lost its screen's picture for a Keysight. Not one value is the first maker's any more, and none the new maker has
    // a command for is empty - whether the way it had before is known, or "No deep capture" was picked and CRT closed since.
    // ###########################################################################################
    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public void A_copy_given_another_makers_way_of_reading_holds_none_of_the_first_makers_commands(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        WaveformFamily before = ScopeCommands.Of(model).Family;

        foreach (WaveformFamily family in WaveformFamilies.Known.Where(family => family != before))
        {
            MainDocument.OscilloscopeRow known = family.FilledInPlaceOf(before, model, Main.Value.Oscilloscopes);
            MainDocument.OscilloscopeRow unknown = family.FilledInPlaceOf(null, model, Main.Value.Oscilloscopes);

            foreach (ScopeModelField field in ScopeModelFields.All.Where(field => field.Command is not null))
            {
                string makers = family.Commands.GetValueOrDefault(field.Command!.Value, string.Empty);

                Assert.True(makers == field.Get(known), $"{family.Name}, {field.Key}: \"{field.Get(known)}\", where it is \"{makers}\"");
                Assert.True(
                    makers.Length == 0 ? field.Get(unknown).Length == 0 : family.Has(field.Command.Value, field.Get(unknown), Main.Value.Oscilloscopes),
                    $"{family.Name}, {field.Key}, no way named: \"{field.Get(unknown)}\", where it is \"{makers}\"");
            }
        }
    }

    // Given its own maker's way of reading again, a copy stays as it is: its commands are that maker's.
    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public void A_copy_given_its_own_makers_way_of_reading_keeps_every_command(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);

        MainDocument.OscilloscopeRow filled = ScopeCommands.Of(model).Family.FilledInPlaceOf(null, model, Main.Value.Oscilloscopes);

        foreach (ScopeModelField field in ScopeModelFields.All.Where(field => field.Get(model).Trim().Length > 0))
        {
            Assert.Equal(field.Get(model), field.Get(filled));
        }
    }

    // What a published model has a command for, its maker's own list has one for too - or choosing that maker would leave it out.
    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public void Every_command_of_a_published_model_is_one_its_makers_list_has(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        WaveformFamily family = ScopeCommands.Of(model).Family;

        Assert.Empty(ScopeModelFields.All
            .Where(field => field.Command is ScopeCommand command && field.Get(model).Trim().Length > 0 && !family.Commands.ContainsKey(command))
            .Select(field => field.Key));
    }

    // Since 2026-12-20 every published model has a deep capture: one without is a model added since, with its values still to come.
    [Fact]
    public void Every_published_model_has_a_deep_capture()
    {
        Assert.Empty(Main.Value.Oscilloscopes.Where(model => string.IsNullOrWhiteSpace(model.WaveformReading)).Select(NameOf));
    }

    [Theory]
    [MemberData(nameof(ModelsWithADeepCapture))]
    public async Task A_model_passes_Test_deep_capture_on_its_makers_simulated_scope_by_its_own_commands(string name)
    {
        MainDocument.OscilloscopeRow model = Named(name);
        DeepMemoryProfile profile = ScopeModelFields.DeepMemoryOf(OscilloscopeEntry.From(model), Measured, out _)!;
        (IScopeClient scope, Func<TimeSpan> now) = SimulatedFor(model, profile);
        var said = new List<TestStep>();

        DeepTestResult result = await new DeepCaptureTest(
                new InItsMakersSpelling(scope, ScopeCommands.Of(model).Family), OscilloscopeEntry.From(model), now, NoPause)
            .RunAsync(said.Add, CancellationToken.None);

        Assert.True(
            result.Passed,
            string.Join(Environment.NewLine, result.Steps.Select(step => $"{step.Name}: {step.Outcome} - {step.Detail}")));
        Assert.Empty(result.ProblemKeys);
    }

    // ###########################################################################################
    // The simulated scope of the model's maker, as the model has it: with the model's own memory depths, found at one of them - a
    // model with no command for its depth on the scope that has none (Siglent's SDS1000CML+), and one with no command to force a
    // trigger on the scope that has none (Keysight's 6000 Series).
    // ###########################################################################################
    private static (IScopeClient Scope, Func<TimeSpan> Now) SimulatedFor(MainDocument.OscilloscopeRow model, DeepMemoryProfile profile)
    {
        ScopeCommands commands = ScopeCommands.Of(model);

        switch (commands.Family)
        {
            case RigolDsFamily:
                var rigol = new SimulatedRigol { Depths = profile.Depths };
                rigol.State[":ACQuire:MDEPth?"] = profile.Depths[0].ToString(System.Globalization.CultureInfo.InvariantCulture);
                return (rigol, () => rigol.Now);

            case RigolDhoFamily:
                return Timed(new SimulatedRigolDho());

            case KeysightFamily:
                return Timed(new SimulatedKeysight { IsNotXSeries = !commands.Has(ScopeCommand.ForceTrigger) });

            case RohdeSchwarzRtaFamily:
                return Timed(new SimulatedRohdeSchwarzRta());

            case RohdeSchwarzMxoFamily:
                return Timed(new SimulatedRohdeSchwarzMxo());

            case SiglentFamily:
                string[] words = [.. profile.Depths.Select(depth => Siglent.DepthWord(depth.ToString(System.Globalization.CultureInfo.InvariantCulture), "k"))];
                bool isWide = MoreThan8Bits.Contains(model.SeriesOrModel.Trim());
                var siglent = new SimulatedSiglent
                {
                    DepthWords = words,
                    AdcBits = isWide ? 12 : 8,
                    DescriptorCodesPerDivision = isWide ? 480 : 30,
                    TakesOnlyItsGuides = true,
                };
                siglent.State[":ACQuire:MDEPth?"] = words[^1];
                return Timed(siglent);

            case SiglentOlderFamily:
                return Timed(new SimulatedSiglentOlder { IsCml = !commands.Has(ScopeCommand.SetMemoryDepth) });

            default:
                throw new InvalidOperationException($"No simulated scope for \"{commands.Family.Name}\"");
        }

        static (IScopeClient, Func<TimeSpan>) Timed(SimulatedScope scope) => (scope, () => scope.Now);
    }

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    private static string NameOf(MainDocument.OscilloscopeRow model) => $"{model.Brand.Trim()} | {model.SeriesOrModel.Trim()}";

    private static MainDocument.OscilloscopeRow Named(string name) => Main.Value.Oscilloscopes.Single(model => NameOf(model) == name);

    // ###########################################################################################
    // SCPI takes a command in any capitals, in its long form or its short one, and a simulated scope only as its maker's commands
    // spell it (WaveformFamily.Commands) - while every published model has its older commands in capitals (":TRIGGER:STATUS?"). So
    // each command sent is handed on in the maker's spelling: its header alone, what follows it as it is. A header that is none of
    // the maker's however it is spelt (SimulatedScope.Names) - a command misspelt - is handed on as sent, and fails there.
    //
    // Three commands are written otherwise on purpose: the DHO and MHO guides name the time offset ":TIMebase[:MAIN][:OFFSet]", and
    // their models write its optional parts out, as those guides' own examples do; Keysight's guides name the edge trigger's
    // level ":TRIGger[:EDGE]:LEVel", which the 2000 X's model has always sent without its optional part; and the RTA4000's guide
    // names the trigger level by its channel's number, "TRIGger:A:LEVel<n>", 1 where there is none - as its model has always asked.
    // ###########################################################################################
    private sealed class InItsMakersSpelling(IScopeClient scope, WaveformFamily family) : IScopeClient
    {
        private static readonly (string Written, string Known)[] WrittenOtherwise =
        [
            (":TIMebase:MAIN:OFFSet?", ":TIMebase:OFFSet?"),
            (":TRIGger:LEVel?", ":TRIGger:EDGE:LEVel?"),
            (":TRIGger:LEVel", ":TRIGger:EDGE:LEVel"),
            ("TRIGger:A:LEVel?", "TRIGger:A:LEVel1?"),
        ];

        private readonly string[] thisKnown =
        [
            .. family.Commands.Values
                .SelectMany(value => value.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                .Select(command => command.Split(' ')[0])
                .Distinct(StringComparer.Ordinal),
        ];

        public Task SendAsync(string commandText, CancellationToken cancellationToken) =>
            scope.SendAsync(this.AsItsMakerSpellsIt(commandText), cancellationToken);

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken) =>
            scope.QueryLineAsync(this.AsItsMakerSpellsIt(commandText), cancellationToken);

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            scope.QueryBinaryBlockAsync(this.AsItsMakerSpellsIt(commandText), cancellationToken);

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, Func<int, long> bytesOf, CancellationToken cancellationToken) =>
            scope.QueryBinaryBlockAsync(this.AsItsMakerSpellsIt(commandText), bytesOf, cancellationToken);

        private string AsItsMakerSpellsIt(string sent)
        {
            string text = sent.Trim();
            int space = text.IndexOf(' ', StringComparison.Ordinal);
            string header = space < 0 ? text : text[..space];
            string rest = space < 0 ? string.Empty : text[space..];

            foreach ((string written, string known) in WrittenOtherwise)
            {
                if (SimulatedScope.Names(written, header) && this.thisKnown.Contains(known, StringComparer.Ordinal))
                {
                    return known + rest;
                }
            }

            // As it was sent, where it is the maker's spelling already - two of a maker's commands may differ in a colon alone.
            return this.thisKnown.Contains(header, StringComparer.Ordinal) ? text
                : this.thisKnown.FirstOrDefault(known => SimulatedScope.Names(known, header)) is { } spelt ? spelt + rest
                : text;
        }
    }

    // The main file as it ships: the installers' data pack (Assets/Data, the CRT 4.0 tree since 2026-11-22).
    private static string MainFilePath()
    {
        string? folder = AppContext.BaseDirectory;
        while (folder is not null && !File.Exists(Path.Combine(folder, "Classic-Repair-Toolbox.slnx")))
        {
            folder = Path.GetDirectoryName(folder);
        }

        Assert.NotNull(folder);

        return Path.Combine(folder!, "Assets", "Data", DataTreeLayout.MainFileName);
    }
}
