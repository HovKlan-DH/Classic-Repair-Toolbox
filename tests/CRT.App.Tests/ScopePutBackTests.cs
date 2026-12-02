using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// An oscilloscope put back one setting at a time (ScopePutBack): each command waited for with "*OPC?", each setting read back
// and sent once more when it did not hold, and running again waited for - the DS2202A lost a read range sent in one burst
// and said "STOP" when asked straight after ":RUN" (2026-12-01).
public sealed class ScopePutBackTests
{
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

            if (this.ChecksRange && ScopePutBack.SettingOf(commandText) is { } range && range.Query is ":WAVeform:STARt?" or ":WAVeform:STOP?")
            {
                long value = long.Parse(range.Value, System.Globalization.CultureInfo.InvariantCulture);
                bool isStart = range.Query == ":WAVeform:STARt?";
                long other = long.Parse(this.State[isStart ? ":WAVeform:STOP?" : ":WAVeform:STARt?"], System.Globalization.CultureInfo.InvariantCulture);
                if (isStart ? value > other : value < other)
                {
                    return Task.CompletedTask;
                }
            }

            if (commandText == ":RUN")
            {
                this.thisStoppedLooksLeft = stoppedLooks;
                this.State[":TRIGger:STATus?"] = "TD";
            }

            int space = commandText.IndexOf(' ', StringComparison.Ordinal);
            if (space > 0)
            {
                int sends = this.thisSendsOf.GetValueOrDefault(commandText) + 1;
                this.thisSendsOf[commandText] = sends;
                if (sends > ignoredSends)
                {
                    this.State[commandText[..space] + "?"] = commandText[(space + 1)..];
                }
            }

            return Task.CompletedTask;
        }

        public Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Sent.Add(commandText);
            if (commandText == ScopePutBack.Status && this.thisStoppedLooksLeft > 0)
            {
                this.thisStoppedLooksLeft--;
                return Task.FromResult("STOP");
            }

            return Task.FromResult(commandText == ScopePutBack.Finished ? "1" : this.State.GetValueOrDefault(commandText, "STOP"));
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) =>
            throw new NotSupportedException();
    }

    private static Task NoPause(TimeSpan pause, CancellationToken cancellationToken) => Task.CompletedTask;

    [Fact]
    public async Task Each_command_is_waited_for_and_a_setting_read_back()
    {
        var scope = new FakeScope();

        await ScopePutBack.SendAsync(scope, [":WAVeform:MODE NORM", string.Empty, ":RUN"], CancellationToken.None);

        Assert.Equal([":WAVeform:MODE NORM", "*OPC?", ":WAVeform:MODE?", ":RUN", "*OPC?"], scope.Sent);
    }

    // The DS2202A's read range, lost the first time: sent once more, and held.
    [Fact]
    public async Task A_setting_that_did_not_hold_is_sent_once_more()
    {
        var scope = new FakeScope(ignoredSends: 1);

        await ScopePutBack.SendAsync(scope, [":WAVeform:STARt 1"], CancellationToken.None);

        Assert.Equal("1", scope.State[":WAVeform:STARt?"]);
        Assert.Equal(2, scope.Sent.Count(sent => sent == ":WAVeform:STARt 1"));
    }

    // One that never holds is sent twice and no more - the snapshot after says it - and the next is still put back.
    [Fact]
    public async Task A_setting_that_never_holds_is_sent_twice_and_the_rest_still_put_back()
    {
        var scope = new FakeScope(ignoredSends: 2);

        await ScopePutBack.SendAsync(scope, [":WAVeform:STARt 1", ":RUN"], CancellationToken.None);

        Assert.Equal(2, scope.Sent.Count(sent => sent == ":WAVeform:STARt 1"));
        Assert.Contains(":RUN", scope.Sent);
    }

    // Answers alike as numbers are the same setting: "1.400000e+06" is 1400000.
    [Fact]
    public async Task An_answer_in_another_spelling_of_the_same_number_holds()
    {
        var scope = new FakeScope();
        scope.State[":ACQuire:MDEPth?"] = "1.400000e+06";

        await ScopePutBack.SendAsync(scope, [":ACQuire:MDEPth 1.400000e+06"], CancellationToken.None);

        Assert.Single(scope.Sent, sent => sent == ":ACQuire:MDEPth 1.400000e+06");
    }

    [Fact]
    public async Task A_command_that_fails_leaves_the_others_to_try()
    {
        var scope = new FakeScope { Failing = ":WAVeform:MODE NORM" };

        await ScopePutBack.SendAsync(scope, [":WAVeform:MODE NORM", ":WAVeform:STARt 1"], CancellationToken.None);

        Assert.Equal("1", scope.State[":WAVeform:STARt?"]);
    }

    // Down from the memory's points to the screen's: start first, then stop - each held, nothing sent again.
    [Fact]
    public async Task A_range_is_set_start_first_and_read_back()
    {
        var scope = new FakeScope { ChecksRange = true };
        scope.State[":WAVeform:STARt?"] = "20001";
        scope.State[":WAVeform:STOP?"] = "120000";

        await ScopePutBack.RangeAsync(scope, ":WAVeform:STARt 1", ":WAVeform:STOP 1400", CancellationToken.None);

        Assert.Equal(("1", "1400"), (scope.State[":WAVeform:STARt?"], scope.State[":WAVeform:STOP?"]));
        Assert.Equal(
            [":WAVeform:STARt 1", "*OPC?", ":WAVeform:STOP 1400", "*OPC?", ":WAVeform:STARt?", ":WAVeform:STOP?"],
            scope.Sent);
    }

    // Up past the stop there is: the start refused, so the two are sent once more the other way round.
    [Fact]
    public async Task A_range_whose_start_would_pass_the_stop_is_sent_once_more_the_other_way_round()
    {
        var scope = new FakeScope { ChecksRange = true };
        scope.State[":WAVeform:STARt?"] = "20001";
        scope.State[":WAVeform:STOP?"] = "120000";

        await ScopePutBack.RangeAsync(scope, ":WAVeform:STARt 650001", ":WAVeform:STOP 750000", CancellationToken.None);

        Assert.Equal(("650001", "750000"), (scope.State[":WAVeform:STARt?"], scope.State[":WAVeform:STOP?"]));
    }

    // Asked at once after ":RUN" the DS2202A says "STOP" - running again is waited for.
    [Fact]
    public async Task Running_again_is_waited_for()
    {
        var scope = new FakeScope(stoppedLooks: 3);
        await scope.SendAsync(":RUN", CancellationToken.None);
        scope.Sent.Clear();

        await ScopePutBack.RunningAgainAsync(scope, NoPause, CancellationToken.None);

        Assert.Equal(4, scope.Sent.Count(sent => sent == ScopePutBack.Status));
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

        await ScopePutBack.RunningAgainAsync(scope, NoPause, CancellationToken.None);

        Assert.Single(scope.Sent, sent => sent == ":RUN");
        Assert.Equal(lookHalfway + 1, scope.Sent.TakeWhile(sent => sent != ":RUN").Count(sent => sent == ScopePutBack.Status));
    }

    // A scope that never runs again is not waited for past RunningAgainWithin.
    [Fact]
    public async Task A_scope_that_never_runs_is_waited_for_no_longer_than_its_limit()
    {
        var scope = new FakeScope(stoppedLooks: int.MaxValue);
        await scope.SendAsync(":RUN", CancellationToken.None);
        scope.Sent.Clear();

        await ScopePutBack.RunningAgainAsync(scope, NoPause, CancellationToken.None);

        Assert.Equal((int)(ScopePutBack.RunningAgainWithin / ScopePutBack.LookEvery) + 1, scope.Sent.Count(sent => sent == ScopePutBack.Status));
    }

    [Theory]
    [InlineData(":ACQuire:MDEPth 56000000", ":ACQuire:MDEPth?", "56000000")]
    [InlineData(":TIMebase:SCALe 1.000000e-05", ":TIMebase:SCALe?", "1.000000e-05")]
    public void A_setting_is_read_back_by_its_header(string command, string query, string value)
    {
        Assert.Equal((query, value), ScopePutBack.SettingOf(command));
    }

    [Theory]
    [InlineData(":RUN")]
    [InlineData(":STOP")]
    [InlineData(":WAVeform:MODE ")]
    public void A_command_without_a_value_is_not_read_back(string command)
    {
        Assert.Null(ScopePutBack.SettingOf(command));
    }
}
