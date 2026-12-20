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

            case KeysightFamily:
                return Timed(new SimulatedKeysight { IsNotXSeries = !commands.Has(ScopeCommand.ForceTrigger) });

            case RohdeSchwarzRtaFamily:
                return Timed(new SimulatedRohdeSchwarzRta());

            case RohdeSchwarzMxoFamily:
                return Timed(new SimulatedRohdeSchwarzMxo());

            case SiglentFamily:
                string[] words = [.. profile.Depths.Select(depth => Siglent.DepthWord(depth.ToString(System.Globalization.CultureInfo.InvariantCulture), "k"))];
                var siglent = new SimulatedSiglent { DepthWords = words };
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
