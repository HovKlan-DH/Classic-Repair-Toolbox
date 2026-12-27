using System.Text;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// "Try it" on the Oscilloscope tab's model editor (ScopeCommandTrial): one command, as the box
// holds it, sent to a scope - here a fake one that answers from a table and records what it was
// sent - and its answer said in plain words. What goes down the wire to someone's scope is the
// point: a Set command must set the value the scope already HAS, so trying it changes nothing.
public sealed class ScopeCommandTrialTests
{
    private sealed class FakeScope : IScopeClient
    {
        private readonly Dictionary<string, string> thisAnswers;

        public FakeScope(Dictionary<string, string>? answers = null) => this.thisAnswers = answers ?? new();

        public List<string> Sent { get; } = new();

        public byte[] Picture { get; set; } = [];

        public async Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
        }

        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
            return this.thisAnswers.TryGetValue(commandText, out string? answer) ? answer : "0,\"No error\"";
        }

        public async Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            await Task.Yield();
            return this.Picture;
        }
    }

    private static MainDocument.OscilloscopeRow Model() => new()
    {
        Brand = "Voltcraft",
        SeriesOrModel = "DOV702",
        Identify = "*IDN?",
        DrainErrorQueue = ":SYST:ERR?",
        OperationComplete = "*OPC?",
        Stop = ":STOP",
        QueryTriggerLevel = ":TRIG:EDGE:LEV?",
        SetTriggerLevel = ":TRIG:EDGE:LEV {0}",
        QueryTimeDiv = ":TIM:SCAL?",
        SetTimeDiv = ":TIM:SCAL",
        DumpImage = ":DISP:DATA?",
    };

    private static Task<ScopeTrialOutcome> Try(FakeScope scope, MainDocument.OscilloscopeRow model, ScopeCommand command, List<string>? log = null) =>
        ScopeCommandTrial.TryAsync(scope, model, command, line => log?.Add(line), CancellationToken.None);

    [Fact]
    public async Task A_query_says_what_the_scope_answered_with_the_serial_masked()
    {
        var scope = new FakeScope(new() { ["*IDN?"] = "OWON,ADS822A,SN1234567,V1.2" });
        var log = new List<string>();

        ScopeTrialOutcome outcome = await Try(scope, Model(), ScopeCommand.Identify, log);

        Assert.True(outcome.Worked);
        Assert.Equal(["*IDN?"], scope.Sent);
        Assert.Contains("ADS822A", outcome.Reply);
        Assert.DoesNotContain("SN1234567", outcome.Reply);
        Assert.DoesNotContain(log, line => line.Contains("SN1234567"));
        Assert.Contains("SCPI >> *IDN?", log);
    }

    [Fact]
    public async Task An_empty_command_is_not_sent()
    {
        var scope = new FakeScope();
        MainDocument.OscilloscopeRow model = Model();
        model.Run = "  ";

        ScopeTrialOutcome outcome = await Try(scope, model, ScopeCommand.Run);

        Assert.False(outcome.Worked);
        Assert.Equal(ScopeCommandTrial.NoCommand, outcome.Reply);
        Assert.Empty(scope.Sent);
    }

    // The keyboard steps need a number: an answer CRT cannot read as one is a command that fails.
    [Fact]
    public async Task A_query_for_a_number_says_the_number_or_that_it_is_none()
    {
        ScopeTrialOutcome read = await Try(new FakeScope(new() { [":TIM:SCAL?"] = "1.0e-3" }), Model(), ScopeCommand.QueryTimeDiv);
        ScopeTrialOutcome garbled = await Try(new FakeScope(new() { [":TIM:SCAL?"] = "1 ms" }), Model(), ScopeCommand.QueryTimeDiv);

        Assert.True(read.Worked);
        Assert.Contains("1ms", read.Reply, StringComparison.OrdinalIgnoreCase);
        Assert.False(garbled.Worked);
        Assert.Contains("no number", garbled.Reply);
    }

    // A command that answers nothing: sent, then the model's own Finished and Last error asked,
    // as the palettes do - an error the scope kept means it did not take it.
    [Fact]
    public async Task A_command_that_answers_nothing_is_followed_by_finished_and_last_error()
    {
        var scope = new FakeScope(new() { ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, Model(), ScopeCommand.Stop);

        Assert.True(outcome.Worked);
        Assert.Equal([":STOP", "*OPC?", ":SYST:ERR?"], scope.Sent);
        Assert.Contains("Finished: 1", outcome.Reply);
    }

    [Fact]
    public async Task An_error_the_scope_keeps_after_a_command_means_it_did_not_take_it()
    {
        var scope = new FakeScope(new() { [":SYST:ERR?"] = "-113,\"Undefined header\"" });

        ScopeTrialOutcome outcome = await Try(scope, Model(), ScopeCommand.Stop);

        Assert.False(outcome.Worked);
        Assert.Contains("Undefined header", outcome.Reply);
    }

    [Theory]
    [InlineData("0,\"No error\"", false)]
    [InlineData("+0,\"No error\"", false)]
    [InlineData("-113,\"Undefined header\"", true)]
    [InlineData("+222,\"Data out of range\"", true)]
    [InlineData("No error", false)]
    [InlineData("", false)]
    public void An_answer_of_last_error_names_an_error_by_its_number(string reply, bool isAnError)
    {
        Assert.Equal(isAnError, ScopeCommandTrial.IsAnError(reply));
    }

    // Trying a Set command changes nothing on the scope: the value set is the one read first.
    [Fact]
    public async Task A_set_command_sets_the_value_the_scope_already_has()
    {
        var scope = new FakeScope(new() { [":TRIG:EDGE:LEV?"] = "1.5" });

        ScopeTrialOutcome outcome = await Try(scope, Model(), ScopeCommand.SetTriggerLevel);

        Assert.True(outcome.Worked);
        Assert.Equal([":TRIG:EDGE:LEV?", ":TRIG:EDGE:LEV 1.5", "*OPC?", ":SYST:ERR?"], scope.Sent);
        Assert.Contains("1.5V", outcome.Reply);
    }

    // Without "{0}", the value goes at the end - the palettes' own rule.
    [Fact]
    public async Task A_set_command_without_a_place_for_the_value_gets_it_at_the_end()
    {
        var scope = new FakeScope(new() { [":TIM:SCAL?"] = "0.001" });

        await Try(scope, Model(), ScopeCommand.SetTimeDiv);

        Assert.Contains(":TIM:SCAL 0.001", scope.Sent);
    }

    [Fact]
    public async Task A_set_command_whose_read_command_is_missing_or_unreadable_sends_nothing_set()
    {
        MainDocument.OscilloscopeRow noRead = Model();
        noRead.QueryTriggerLevel = string.Empty;
        var silent = new FakeScope();

        ScopeTrialOutcome missing = await Try(silent, noRead, ScopeCommand.SetTriggerLevel);

        Assert.False(missing.Worked);
        Assert.Contains("Read trigger level", missing.Reply);
        Assert.Empty(silent.Sent);

        var garbled = new FakeScope(new() { [":TRIG:EDGE:LEV?"] = "LEVEL?" });
        ScopeTrialOutcome unreadable = await Try(garbled, Model(), ScopeCommand.SetTriggerLevel);

        Assert.False(unreadable.Worked);
        Assert.Equal([":TRIG:EDGE:LEV?"], garbled.Sent);
    }

    // ------------------------------------------------------------------ the screen picture

    private static byte[] Block(byte[] payload)
    {
        string length = payload.Length.ToString(System.Globalization.CultureInfo.InvariantCulture);
        return [.. Encoding.ASCII.GetBytes($"#{length.Length}{length}"), .. payload];
    }

    private static byte[] Bmp(int width, int height)
    {
        byte[] bmp = new byte[54];
        bmp[0] = (byte)'B';
        bmp[1] = (byte)'M';
        BitConverter.GetBytes(54).CopyTo(bmp, 2);
        BitConverter.GetBytes(40).CopyTo(bmp, 14);
        BitConverter.GetBytes(width).CopyTo(bmp, 18);
        BitConverter.GetBytes(height).CopyTo(bmp, 22);
        BitConverter.GetBytes((short)1).CopyTo(bmp, 26);
        BitConverter.GetBytes((short)24).CopyTo(bmp, 28);
        return bmp;
    }

    [Fact]
    public async Task The_screen_picture_says_what_came_back()
    {
        var scope = new FakeScope { Picture = Block(Bmp(800, 480)) };

        ScopeTrialOutcome outcome = await Try(scope, Model(), ScopeCommand.DumpImage);

        Assert.True(outcome.Worked);
        Assert.Contains("BMP", outcome.Reply);
        Assert.Contains("800x480", outcome.Reply);
    }

    [Fact]
    public void A_png_or_jpeg_picture_is_one_too_and_anything_else_is_not()
    {
        byte[] png = [0x89, (byte)'P', (byte)'N', (byte)'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, (byte)'I', (byte)'H', (byte)'D', (byte)'R', 0, 0, 3, 32, 0, 0, 1, 224];

        Assert.Contains("PNG picture of 800x480", ScopeCommandTrial.DescribePicture(Block(png)).Reply);
        Assert.True(ScopeCommandTrial.DescribePicture(Block([0xFF, 0xD8, 0xFF, 0xE0])).Worked);

        ScopeTrialOutcome text = ScopeCommandTrial.DescribePicture(Block(Encoding.ASCII.GetBytes("not a picture")));
        Assert.False(text.Worked);
        Assert.Contains("not as a picture", text.Reply);
    }

    // A JPEG's size is said too - read by CRT's one reader of picture headers, past the segments
    // before its frame header (code review, 2026-10-29: read here by hand, it was never said).
    [Fact]
    public void A_jpeg_picture_says_its_size_from_its_frame_header()
    {
        byte[] jpeg =
        [
            0xFF, 0xD8,
            0xFF, 0xE0, 0x00, 0x06, (byte)'J', (byte)'F', (byte)'I', (byte)'F',
            0xFF, 0xC0, 0x00, 0x11, 0x08, 0x01, 0xE0, 0x03, 0x20, 0x03, 0x01, 0x22, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01,
            0xFF, 0xD9,
        ];

        Assert.Contains("JPEG picture of 800x480", ScopeCommandTrial.DescribePicture(Block(jpeg)).Reply);
    }

    // A PNG whose signature was damaged in transit is no PNG - its size would be whatever bytes sit
    // where the header should be (WorkbookPdfExporter's own reason to check all eight bytes).
    [Fact]
    public void A_png_with_a_damaged_signature_is_no_picture()
    {
        byte[] damaged = [0x89, (byte)'P', (byte)'N', (byte)'G', 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, (byte)'I', (byte)'H', (byte)'D', (byte)'R', 0, 0, 3, 32, 0, 0, 1, 224, 0];

        Assert.False(ScopeCommandTrial.DescribePicture(Block(damaged)).Worked);
    }

    // ###########################################################################################
    // WHAT IT TRIGGERS ON (owner request, 2026-12-04: "populate them in the "Edit my model""; ScopeTriggerTypes). A trigger type changes
    // the scope as nothing tried before does, so "Try it" reads what it triggers on first, sends the type, and PUTS THE TRIGGER BACK AS
    // FOUND - and sends nothing where it could not.
    // ###########################################################################################
    private static MainDocument.OscilloscopeRow TriggerModel()
    {
        MainDocument.OscilloscopeRow model = Model();
        model.QueryTriggerMode = ":TRIG:MODE?";
        model.QueryTriggerEdge = ":TRIG:EDGE:SLOP?";
        model.TriggerRisingEdge = ":TRIG:MODE EDGE;:TRIG:EDGE:SLOP POS";
        model.TriggerFallingEdge = ":TRIG:MODE EDGE;:TRIG:EDGE:SLOP NEG";
        model.QueryPulseTrigger = ":TRIG:PULS:WHEN?";
        model.QueryPulseWidthLonger = ":TRIG:PULS:LWID?";
        model.QueryPulseWidthShorter = ":TRIG:PULS:UWID?";
        model.TriggerHighPulseLonger = ":TRIG:MODE PULS;:TRIG:PULS:WHEN PGR;:TRIG:PULS:LWID {0}";
        model.TriggerLowPulseShorter = ":TRIG:MODE PULS;:TRIG:PULS:WHEN NLES;:TRIG:PULS:UWID {0}";
        model.QueryPulseTriggerLevel = ":TRIG:PULS:LEV?";
        model.SetPulseTriggerLevel = ":TRIG:PULS:LEV {0}";
        return model;
    }

    [Fact]
    public async Task A_trigger_type_is_tried_and_the_trigger_put_back_as_found()
    {
        var scope = new FakeScope(new() { [":TRIG:MODE?"] = "EDGE", [":TRIG:EDGE:SLOP?"] = "POS", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, TriggerModel(), ScopeCommand.TriggerFallingEdge);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal(
            [":TRIG:MODE?", ":TRIG:EDGE:SLOP?",
             ":TRIG:MODE EDGE", ":TRIG:EDGE:SLOP NEG", "*OPC?", ":SYST:ERR?",
             ":TRIG:MODE EDGE", ":TRIG:EDGE:SLOP POS", "*OPC?", ":SYST:ERR?"],
            scope.Sent);
        Assert.Contains("Put back as found: a rising edge.", outcome.Reply);
    }

    // A pulse at the width the scope has for it - and a pulse found put back at its own.
    [Fact]
    public async Task A_pulse_is_tried_at_the_width_the_scope_has_and_one_found_is_put_back_at_its_own()
    {
        var scope = new FakeScope(new()
        {
            [":TRIG:MODE?"] = "PULS",
            [":TRIG:PULS:WHEN?"] = "NLES",
            [":TRIG:PULS:UWID?"] = "5.000000e-07",
            [":TRIG:PULS:LWID?"] = "2.000000e-06",
            ["*OPC?"] = "1",
        });

        ScopeTrialOutcome outcome = await Try(scope, TriggerModel(), ScopeCommand.TriggerHighPulseLonger);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal(
            [":TRIG:MODE?", ":TRIG:PULS:WHEN?", ":TRIG:PULS:UWID?", ":TRIG:PULS:LWID?",
             ":TRIG:MODE PULS", ":TRIG:PULS:WHEN PGR", ":TRIG:PULS:LWID 2e-06", "*OPC?", ":SYST:ERR?",
             ":TRIG:MODE PULS", ":TRIG:PULS:WHEN NLES", ":TRIG:PULS:UWID 5e-07", "*OPC?", ":SYST:ERR?"],
            scope.Sent);
        Assert.Contains("Put back as found: a low pulse shorter than 500ns.", outcome.Reply);
    }

    // Another kind of trigger, an answer CRT cannot read, either edge: it could not be put back - nothing is sent.
    [Theory]
    [InlineData("SLOP", "POS")]
    [InlineData("EDGE", "RFAL")]
    [InlineData("EDGE", "sideways")]
    public async Task Nothing_is_sent_where_the_trigger_could_not_be_put_back(string mode, string edge)
    {
        var scope = new FakeScope(new() { [":TRIG:MODE?"] = mode, [":TRIG:EDGE:SLOP?"] = edge });

        ScopeTrialOutcome outcome = await Try(scope, TriggerModel(), ScopeCommand.TriggerRisingEdge);

        Assert.False(outcome.Worked);
        Assert.Contains("cannot set again", outcome.Reply);
        Assert.All(scope.Sent, sent => Assert.EndsWith("?", sent, StringComparison.Ordinal));
    }

    // Nor without a reading to find it by, or the type found to put it back with.
    [Fact]
    public async Task Nothing_is_sent_without_what_it_needs_to_put_the_trigger_back()
    {
        MainDocument.OscilloscopeRow noEdge = TriggerModel();
        noEdge.QueryTriggerEdge = null;
        var scope = new FakeScope(new() { [":TRIG:MODE?"] = "EDGE" });

        ScopeTrialOutcome outcome = await Try(scope, noEdge, ScopeCommand.TriggerFallingEdge);

        Assert.False(outcome.Worked);
        Assert.Contains("\"Read trigger edge\"", outcome.Reply);
        Assert.Equal([":TRIG:MODE?"], scope.Sent);

        MainDocument.OscilloscopeRow noRising = TriggerModel();
        noRising.TriggerRisingEdge = null;
        scope = new FakeScope(new() { [":TRIG:MODE?"] = "EDGE", [":TRIG:EDGE:SLOP?"] = "POS" });

        outcome = await Try(scope, noRising, ScopeCommand.TriggerFallingEdge);

        Assert.False(outcome.Worked);
        Assert.Contains("\"Trigger on a rising edge\"", outcome.Reply);
        Assert.All(scope.Sent, sent => Assert.EndsWith("?", sent, StringComparison.Ordinal));
    }

    // An error the scope kept after the type tried is said - the trigger is put back all the same.
    [Fact]
    public async Task A_type_the_scope_did_not_take_is_said_and_the_trigger_put_back_all_the_same()
    {
        var scope = new ErrorAfterFirstSend(new() { [":TRIG:MODE?"] = "EDGE", [":TRIG:EDGE:SLOP?"] = "NEG", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await ScopeCommandTrial.TryAsync(scope, TriggerModel(), ScopeCommand.TriggerRisingEdge, _ => { }, CancellationToken.None);

        Assert.False(outcome.Worked);
        Assert.Contains("But the scope says: -113,\"Undefined header\"", outcome.Reply);
        Assert.Equal([":TRIG:MODE EDGE", ":TRIG:EDGE:SLOP NEG"], scope.Sends[^2..]);
    }

    private sealed class ErrorAfterFirstSend(Dictionary<string, string> answers) : IScopeClient
    {
        private bool thisErrorWaiting;

        public List<string> Sends { get; } = new();

        // An error kept from the first command sent, said at the next "Last error".
        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.thisErrorWaiting |= this.Sends.Count == 0;
            this.Sends.Add(commandText);
            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            if (commandText == ":SYST:ERR?" && this.thisErrorWaiting)
            {
                this.thisErrorWaiting = false;
                return Task.FromResult("-113,\"Undefined header\"");
            }

            return Task.FromResult(answers.TryGetValue(commandText, out string? answer) ? answer : "0,\"No error\"");
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => Task.FromResult(Array.Empty<byte>());
    }

    // No command is CRT's own (owner request, 2026-12-04: "do not use any builtin commands"): on a model read as Rigol DS an empty one is
    // still empty, and nothing is sent - Rigol's are written into the model's boxes instead (RigolDsCommands), where they are seen.
    [Fact]
    public async Task On_a_model_read_as_Rigol_DS_an_empty_one_is_not_sent_either()
    {
        MainDocument.OscilloscopeRow model = Model();
        model.WaveformReading = WaveformFamilies.RigolDs;
        model.QueryTriggerMode = ":TRIGger:MODE?";
        var scope = new FakeScope(new() { [":TRIGger:MODE?"] = "EDGE", [":TRIGger:EDGe:SLOPe?"] = "POS", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, model, ScopeCommand.TriggerFallingEdge);

        Assert.False(outcome.Worked);
        Assert.Equal(ScopeCommandTrial.NoCommand, outcome.Reply);
        Assert.Empty(scope.Sent);
    }

    // ###########################################################################################
    // A DEEP CAPTURE'S COMMANDS TRIED (owner request, 2026-12-04: every command a model value with "Try it") - each changing nothing: a
    // set-back command sets the scope's own answer again ...
    // ###########################################################################################
    [Fact]
    public async Task A_set_back_command_sets_the_scope_s_own_answer_again()
    {
        MainDocument.OscilloscopeRow model = Model();
        model.QueryMemoryDepth = ":ACQ:MDEP?";
        model.SetMemoryDepth = ":ACQ:MDEP {0}";
        var scope = new FakeScope(new() { [":ACQ:MDEP?"] = "AUTO", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, model, ScopeCommand.SetMemoryDepth);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal([":ACQ:MDEP?", ":ACQ:MDEP AUTO", "*OPC?", ":SYST:ERR?"], scope.Sent);

        // Without the reading nothing is sent.
        model.QueryMemoryDepth = string.Empty;
        var untouched = new FakeScope();
        ScopeTrialOutcome refused = await Try(untouched, model, ScopeCommand.SetMemoryDepth);
        Assert.False(refused.Worked);
        Assert.StartsWith("Fill in \"Read memory depth\" first", refused.Reply, StringComparison.Ordinal);
        Assert.Empty(untouched.Sent);
    }

    // ... a command setting the waveform reader is sent, read, and the reader set back as it was found ...
    [Fact]
    public async Task A_waveform_reader_setting_is_tried_and_put_back_as_found()
    {
        MainDocument.OscilloscopeRow model = Model();
        model.WaveformFromMemory = ":WAV:MODE RAW";
        model.QueryWaveformMode = ":WAV:MODE?";
        model.SetWaveformMode = ":WAV:MODE {0}";
        var scope = new FakeScope(new() { [":WAV:MODE?"] = "NORM", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, model, ScopeCommand.WaveformFromMemory);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal([":WAV:MODE?", ":WAV:MODE RAW", "*OPC?", ":SYST:ERR?", ":WAV:MODE?", ":WAV:MODE NORM", "*OPC?", ":SYST:ERR?"], scope.Sent);
        Assert.Contains("Put back as found: NORM.", outcome.Reply, StringComparison.Ordinal);

        // Nothing sent without the command setting it back.
        model.SetWaveformMode = " ";
        var untouched = new FakeScope();
        ScopeTrialOutcome refused = await Try(untouched, model, ScopeCommand.WaveformFromMemory);
        Assert.StartsWith("Fill in \"Set waveform mode\" first", refused.Reply, StringComparison.Ordinal);
        Assert.Empty(untouched.Sent);
    }

    // ... and the trigger's "on channel 1" only where it looks at channel 1 already, as nothing could set it back to another.
    [Theory]
    [InlineData("CHAN1", true)]
    [InlineData("CHANNEL1", true)]
    [InlineData("CHAN2", false)]
    [InlineData("EXT", false)]
    public async Task The_trigger_s_channel_is_tried_only_where_it_is_channel_1_already(string found, bool tried)
    {
        MainDocument.OscilloscopeRow model = Model();
        model.QueryEdgeTriggerSource = ":TRIG:EDGE:SOUR?";
        model.EdgeTriggerOnChannel1 = ":TRIG:EDGE:SOUR CHAN1";
        var scope = new FakeScope(new() { [":TRIG:EDGE:SOUR?"] = found, ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, model, ScopeCommand.EdgeTriggerOnChannel1);

        Assert.Equal(tried, outcome.Worked);
        Assert.Equal(tried, scope.Sent.Contains(":TRIG:EDGE:SOUR CHAN1"));
        if (!tried)
        {
            Assert.Equal([":TRIG:EDGE:SOUR?"], scope.Sent);
            Assert.Contains($"\"{found}\"", outcome.Reply, StringComparison.Ordinal);
        }
    }

    // The waveform reader's points: a block of them, counted.
    [Fact]
    public async Task The_waveform_points_are_counted()
    {
        MainDocument.OscilloscopeRow model = Model();
        model.QueryWaveformData = ":WAV:DATA?";

        var five = new FakeScope { Picture = Encoding.ASCII.GetBytes("#15abcde") };
        Assert.Equal(new ScopeTrialOutcome(true, "5 points came back."), await Try(five, model, ScopeCommand.QueryWaveformData));

        var none = new FakeScope { Picture = Encoding.ASCII.GetBytes("ERR") };
        Assert.Equal(new ScopeTrialOutcome(false, "3 bytes came back, but no points CRT can read."), await Try(none, model, ScopeCommand.QueryWaveformData));
    }

    // A deep capture's readings said as CRT reads them.
    [Theory]
    [InlineData(ScopeCommand.QueryMemoryDepth, "1.400000e+06", true, "1.400000e+06 - read as 1.4M points")]
    [InlineData(ScopeCommand.QueryMemoryDepth, "AUTO", true, "AUTO - no number of points, as when the scope picks its depth by itself")]
    [InlineData(ScopeCommand.QuerySampleRate, "2.000000e+09", true, "2.000000e+09 - read as 2 GSa/s")]
    [InlineData(ScopeCommand.QuerySampleRate, "fast", false, "The scope answered \"fast\", which is no sample rate CRT can read.")]
    [InlineData(ScopeCommand.QueryChannelShown, "1", true, "1 - read as on")]
    [InlineData(ScopeCommand.QueryChannelShown, "OFF", true, "OFF - read as off")]
    [InlineData(ScopeCommand.QueryChannelShown, "maybe", false, "The scope answered \"maybe\" - CRT reads 1, ON, 0 or OFF.")]
    [InlineData(ScopeCommand.QueryWaveformPreamble, "0,2,1400000,1,5e-10,-0.00035,0,4e-02,-76,127", true, "0,2,1400000,1,5e-10,-0.00035,0,4e-02,-76,127 - read as 1,400,000 points")]
    public async Task A_deep_capture_s_readings_are_said_as_CRT_reads_them(ScopeCommand command, string answer, bool worked, string said)
    {
        MainDocument.OscilloscopeRow model = Model();
        ScopeModelFields.Of(command).Set(model, ":ASK?");

        ScopeTrialOutcome outcome = await Try(new FakeScope(new() { [":ASK?"] = answer }), model, command);

        Assert.Equal(new ScopeTrialOutcome(worked, said), outcome);
    }

    // The pulse trigger's level as the edge's is: set to the level it has.
    [Fact]
    public async Task The_pulse_trigger_level_is_set_to_the_level_it_has()
    {
        var scope = new FakeScope(new() { [":TRIG:PULS:LEV?"] = "1.500000e+00", ["*OPC?"] = "1" });

        ScopeTrialOutcome outcome = await Try(scope, TriggerModel(), ScopeCommand.SetPulseTriggerLevel);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Equal([":TRIG:PULS:LEV?", ":TRIG:PULS:LEV 1.5", "*OPC?", ":SYST:ERR?"], scope.Sent);
    }

    // Its readings said as CRT reads them - an answer CRT cannot read too, the command itself working.
    [Theory]
    [InlineData(ScopeCommand.QueryTriggerEdge, "NEG", "read as a falling edge")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "RFAL", "either edge, which CRT does not set")]
    [InlineData(ScopeCommand.QueryTriggerEdge, "UP", "CRT reads POS, NEG")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "PGR", "a high pulse longer than a width")]
    [InlineData(ScopeCommand.QueryPulseTrigger, "PGL", "no pulse longer or shorter than one width, which is all CRT sets")]
    [InlineData(ScopeCommand.QueryPulseWidthLonger, "1.000000e-06", "1uS")]
    [InlineData(ScopeCommand.QueryPulseTriggerLevel, "-5.000000e-01", "-500mV")]
    public async Task Its_readings_are_said_as_CRT_reads_them(ScopeCommand command, string answer, string said)
    {
        string query = ScopeCommandResolver.GetCommandText(OscilloscopeEntry.From(TriggerModel()), command);

        ScopeTrialOutcome outcome = await Try(new FakeScope(new() { [query] = answer }), TriggerModel(), command);

        Assert.True(outcome.Worked, outcome.Reply);
        Assert.Contains(said, outcome.Reply, StringComparison.Ordinal);
    }
}
