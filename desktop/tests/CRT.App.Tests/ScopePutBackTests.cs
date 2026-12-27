using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// An oscilloscope put back one setting at a time (ScopePutBack): each command waited for with the model's "Finished" ("*OPC?"),
// each setting read back by the model's own reading and sent once more when it did not hold, and running again waited for - the
// DS2202A lost a read range sent in one burst and said "STOP" when asked straight after ":RUN" (2026-12-01).
public sealed class ScopePutBackTests
{
    private const string Status = ":TRIGger:STATus?";

    private const string Finished = "*OPC?";

    // A scope whose settings are what it was last sent - but it ignores the first `ignoredSends` sends of each setting, and
    // says "STOP" for `stoppedLooks` looks after ":RUN".
    private sealed class FakeScope(int ignoredSends = 0, int stoppedLooks = 0) : IScopeClient
    {
        private readonly Dictionary<string, int> thisSendsOf = new(StringComparer.Ordinal);
        private int thisStoppedLooksLeft;

        public Dictionary<string, string> State { get; } = new(StringComparer.Ordinal);

        public List<string> Sent { get; } = new();

        public string? Failing { get; set; }

        // A range's start past its stop, or a stop before its start, is refused - a range checked as the DS2000 does.
        public bool ChecksRange { get; set; }

        public Task SendAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            if (commandText == this.Failing)
            {
                throw new IOException("The scope refused it.");
            }

            int space = commandText.IndexOf(' ', StringComparison.Ordinal);
            string query = space > 0 ? commandText[..space] + "?" : string.Empty;
            string value = space > 0 ? commandText[(space + 1)..] : string.Empty;

            if (this.ChecksRange && query is ":WAVeform:STARt?" or ":WAVeform:STOP?")
            {
                long number = long.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
                bool isStart = query == ":WAVeform:STARt?";
                long other = long.Parse(this.State[isStart ? ":WAVeform:STOP?" : ":WAVeform:STARt?"], System.Globalization.CultureInfo.InvariantCulture);
                if (isStart ? number > other : number < other)
                {
                    return Task.CompletedTask;
                }
            }

            if (commandText == ":RUN")
            {
                this.thisStoppedLooksLeft = stoppedLooks;
                this.State[Status] = "TD";
            }

            if (space > 0)
            {
                int sends = this.thisSendsOf.GetValueOrDefault(commandText) + 1;
                this.thisSendsOf[commandText] = sends;
                if (sends > ignoredSends)
                {
                    this.State[query] = value;
                }
            }

            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            if (commandText == Status && this.thisStoppedLooksLeft > 0)
            {
                this.thisStoppedLooksLeft--;
                return Task.FromResult("STOP");
            }

            return Task.FromResult(commandText == Finished ? "1" : this.State.GetValueOrDefault(commandText, "STOP"));
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            throw new NotSupportedException();
    }

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    private static ScopeCommands Rigol => SimulatedRigol.Commands;

    // "<header> <value>", read back by "<header>?" - as Rigol's set-back commands are.
    private static ScopeSetting Set(string command)
    {
        int space = command.IndexOf(' ', StringComparison.Ordinal);
        return new ScopeSetting(command, command[..space] + "?", command[(space + 1)..]);
    }

    [Fact]
    public async Task Each_command_is_waited_for_and_a_setting_read_back()
    {
        var scope = new FakeScope();

        await ScopePutBack.SendAsync(scope, Rigol, [Set(":WAVeform:MODE NORM"), new ScopeSetting(string.Empty), Rigol.Plain(ScopeCommand.Run)], CancellationToken.None);

        Assert.Equal([":WAVeform:MODE NORM", Finished, ":WAVeform:MODE?", ":RUN", Finished], scope.Sent);
    }

    // Every command is the model's: one without "Finished" is not waited for, and several commands of one value are each sent.
    [Fact]
    public async Task The_models_own_commands_are_sent_and_waited_for()
    {
        var scope = new FakeScope();

        await ScopePutBack.SendAsync(
            scope, SimulatedRigol.CommandsWithout(ScopeCommand.OperationComplete), [new ScopeSetting(":WAVeform:MODE NORM;:WAVeform:FORMat BYTE")], CancellationToken.None);

        Assert.Equal([":WAVeform:MODE NORM", ":WAVeform:FORMat BYTE"], scope.Sent);
    }

    // The DS2202A's read range, lost the first time: sent once more, and held.
    [Fact]
    public async Task A_setting_that_did_not_hold_is_sent_once_more()
    {
        var scope = new FakeScope(ignoredSends: 1);

        await ScopePutBack.SendAsync(scope, Rigol, [Set(":WAVeform:STARt 1")], CancellationToken.None);

        Assert.Equal("1", scope.State[":WAVeform:STARt?"]);
        Assert.Equal(2, scope.Sent.Count(sent => sent == ":WAVeform:STARt 1"));
    }

    // One that never holds is sent twice and no more - the snapshot after says it - and the next is still put back.
    [Fact]
    public async Task A_setting_that_never_holds_is_sent_twice_and_the_rest_still_put_back()
    {
        var scope = new FakeScope(ignoredSends: 2);

        await ScopePutBack.SendAsync(scope, Rigol, [Set(":WAVeform:STARt 1"), Rigol.Plain(ScopeCommand.Run)], CancellationToken.None);

        Assert.Equal(2, scope.Sent.Count(sent => sent == ":WAVeform:STARt 1"));
        Assert.Contains(":RUN", scope.Sent);
    }

    // Answers alike as numbers are the same setting: "1.400000e+06" is 1400000.
    [Fact]
    public async Task An_answer_in_another_spelling_of_the_same_number_holds()
    {
        var scope = new FakeScope();
        scope.State[":ACQuire:MDEPth?"] = "1.400000e+06";

        await ScopePutBack.SendAsync(scope, Rigol, [Rigol.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, "1.400000e+06")], CancellationToken.None);

        Assert.Single(scope.Sent, sent => sent == ":ACQuire:MDEPth 1.400000e+06");
    }

    // A setting the model has no reading of is sent once, never read back.
    [Fact]
    public async Task A_setting_with_nothing_to_read_it_by_is_sent_once()
    {
        var scope = new FakeScope(ignoredSends: 5);

        await ScopePutBack.SendAsync(scope, Rigol, [new ScopeSetting(":WAVeform:STARt 1")], CancellationToken.None);

        Assert.Equal([":WAVeform:STARt 1", Finished], scope.Sent);
    }

    [Fact]
    public async Task A_command_that_fails_leaves_the_others_to_try()
    {
        var scope = new FakeScope { Failing = ":WAVeform:MODE NORM" };

        await ScopePutBack.SendAsync(scope, Rigol, [Set(":WAVeform:MODE NORM"), Set(":WAVeform:STARt 1")], CancellationToken.None);

        Assert.Equal("1", scope.State[":WAVeform:STARt?"]);
    }

    // Down from the memory's points to the screen's: start first, then stop - each held, nothing sent again.
    [Fact]
    public async Task A_range_is_set_start_first_and_read_back()
    {
        var scope = new FakeScope { ChecksRange = true };
        scope.State[":WAVeform:STARt?"] = "20001";
        scope.State[":WAVeform:STOP?"] = "120000";

        await ScopePutBack.RangeAsync(scope, Rigol, Set(":WAVeform:STARt 1"), Set(":WAVeform:STOP 1400"), CancellationToken.None);

        Assert.Equal(("1", "1400"), (scope.State[":WAVeform:STARt?"], scope.State[":WAVeform:STOP?"]));
        Assert.Equal(
            [":WAVeform:STARt 1", Finished, ":WAVeform:STOP 1400", Finished, ":WAVeform:STARt?", ":WAVeform:STOP?"],
            scope.Sent);
    }

    // Up past the stop there is: the start refused, so the two are sent once more the other way round.
    [Fact]
    public async Task A_range_whose_start_would_pass_the_stop_is_sent_once_more_the_other_way_round()
    {
        var scope = new FakeScope { ChecksRange = true };
        scope.State[":WAVeform:STARt?"] = "20001";
        scope.State[":WAVeform:STOP?"] = "120000";

        await ScopePutBack.RangeAsync(scope, Rigol, Set(":WAVeform:STARt 650001"), Set(":WAVeform:STOP 750000"), CancellationToken.None);

        Assert.Equal(("650001", "750000"), (scope.State[":WAVeform:STARt?"], scope.State[":WAVeform:STOP?"]));
    }

    // Asked at once after ":RUN" the DS2202A says "STOP" - running again is waited for.
    [Fact]
    public async Task Running_again_is_waited_for()
    {
        var scope = new FakeScope(stoppedLooks: 3);
        await scope.SendAsync(":RUN", CancellationToken.None);
        scope.Sent.Clear();

        await ScopePutBack.RunningAgainAsync(scope, Rigol, ":RUN", NoPause, CancellationToken.None);

        Assert.Equal(4, scope.Sent.Count(sent => sent == Status));
        Assert.DoesNotContain(":RUN", scope.Sent);
    }

    // Still stopped halfway through the wait: ":RUN" once more - and only once.
    [Fact]
    public async Task Still_stopped_halfway_it_is_sent_RUN_once_more()
    {
        int lookHalfway = (int)(ScopePutBack.RunningAgainWithin / 2 / ScopePutBack.LookEvery);
        var scope = new FakeScope(stoppedLooks: lookHalfway + 1);
        await scope.SendAsync(":RUN", CancellationToken.None);
        scope.Sent.Clear();

        await ScopePutBack.RunningAgainAsync(scope, Rigol, ":RUN", NoPause, CancellationToken.None);

        Assert.Single(scope.Sent, sent => sent == ":RUN");
        Assert.Equal(lookHalfway + 1, scope.Sent.TakeWhile(sent => sent != ":RUN").Count(sent => sent == Status));
    }

    // What makes a scope run again is its "Run" - and the sweep it was found with where a sweep is what makes it run, as "Run" names
    // one of its own there (code review, 2026-12-20). A model without the command setting its sweep has only "Run".
    [Fact]
    public void A_scope_that_runs_by_its_sweep_runs_again_in_the_one_it_was_found_with()
    {
        Assert.Equal(":RUN", Rigol.RunAgain("NORM"));
        Assert.Equal("TRIG_MODE NORM", SimulatedSiglentOlder.Commands.RunAgain("NORM"));
        Assert.Equal(":TRIGger:MODE NORMal", SimulatedSiglent.Commands.RunAgain("NORMal"));
        Assert.Equal("TRIG_MODE AUTO", SimulatedSiglentOlder.Commands.RunAgain(string.Empty));

        ScopeCommands noSweep = ScopeCommands.Of(OscilloscopeModelRules.With(SimulatedSiglentOlder.Model, copy => copy.SetTriggerSweep = string.Empty));
        Assert.Equal("TRIG_MODE AUTO", noSweep.RunAgain("NORM"));
    }

    // A scope that never runs again is not waited for past RunningAgainWithin.
    [Fact]
    public async Task A_scope_that_never_runs_is_waited_for_no_longer_than_its_limit()
    {
        var scope = new FakeScope(stoppedLooks: int.MaxValue);
        await scope.SendAsync(":RUN", CancellationToken.None);
        scope.Sent.Clear();

        await ScopePutBack.RunningAgainAsync(scope, Rigol, ":RUN", NoPause, CancellationToken.None);

        Assert.Equal((int)(ScopePutBack.RunningAgainWithin / ScopePutBack.LookEvery) + 1, scope.Sent.Count(sent => sent == Status));
    }

    // A model without "Trigger state" cannot tell whether it runs: nothing is asked.
    [Fact]
    public async Task Running_again_is_not_asked_of_a_model_without_its_trigger_state()
    {
        var scope = new FakeScope(stoppedLooks: 3);

        await ScopePutBack.RunningAgainAsync(
            scope, SimulatedRigol.CommandsWithout(ScopeCommand.QueryActiveTrigger), ":RUN", NoPause, CancellationToken.None);

        Assert.Empty(scope.Sent);
    }

    // A setting as the model's commands make it: its value where "{0}" stands, read back by the model's reading - which it names, so
    // that its answer is read as the model's family reads it (WaveformFamily.Read).
    [Fact]
    public void A_setting_is_the_models_set_command_and_reading()
    {
        Assert.Equal(
            new ScopeSetting(":ACQuire:MDEPth 56000000", ":ACQuire:MDEPth?", "56000000", ScopeCommand.QueryMemoryDepth),
            Rigol.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, "56000000"));
        Assert.Equal(new ScopeSetting(":RUN"), Rigol.Plain(ScopeCommand.Run));
    }

    // A command the model does not have is nothing to send - never the bare value, which a scope would be sent as a command.
    [Fact]
    public void A_setting_of_a_command_the_model_lacks_is_nothing_to_send()
    {
        ScopeCommands without = SimulatedRigol.CommandsWithout(ScopeCommand.SetMemoryDepth);

        Assert.Equal(string.Empty, without.Fill(ScopeCommand.SetMemoryDepth, "56000000"));
        Assert.Equal(string.Empty, without.Setting(ScopeCommand.SetMemoryDepth, ScopeCommand.QueryMemoryDepth, "56000000").Command);
    }
}
