using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The oscilloscope's own frequency counter (ScopeCounter; owner report, 2026-12-03: 985.257 kHz on it, 985.261 kHz in CRT).
public sealed class ScopeCounterTests
{
    private sealed class FakeScope(params string?[] answers) : IScopeClient
    {
        private int thisAnswered;

        public List<string> Asked { get; } = new();

        public Task SendAsync(string commandText, CancellationToken cancellationToken) =>
            throw new InvalidOperationException("The counter is never set.");

        // Null: no answer, as an oscilloscope that does not know the question gives none.
        public async Task<string> QueryLineAsync(string commandText, CancellationToken cancellationToken)
        {
            this.Asked.Add(commandText);

            if (answers[this.thisAnswered++] is { } answer)
            {
                return answer;
            }

            await Task.Delay(Timeout.Infinite, cancellationToken);
            return string.Empty;
        }

        public Task<byte[]> QueryBinaryBlockAsync(string commandText, CancellationToken cancellationToken) => throw new NotSupportedException();
    }

    [Theory]
    [InlineData("CHAN1", "9.852573e+05", 985257.3)]
    [InlineData("CHANnel1\n", " 50 ", 50.0)]
    // Nothing counted: SCPI's "not a number", none, no number at all.
    [InlineData("CHAN1", "9.91E+37", null)]
    [InlineData("CHAN1", "0.000000e+00", null)]
    [InlineData("CHAN1", "*****", null)]
    public async Task It_is_asked_what_it_counts_on_channel_1(string source, string value, double? hertz)
    {
        var scope = new FakeScope(source, value);

        Assert.Equal(hertz, await new ScopeCounter().ReadAsync(scope, SimulatedRigol.Commands, CancellationToken.None));
        Assert.Equal([":MEASure:COUNter:SOURce?", ":MEASure:COUNter:VALue?"], scope.Asked);
    }

    // Counting another channel, or switched off, it says nothing of this pin - and is not set to.
    [Theory]
    [InlineData("OFF")]
    [InlineData("CHAN2")]
    [InlineData("")]
    public async Task One_that_counts_something_else_is_left_alone(string source)
    {
        var scope = new FakeScope(source);

        Assert.Null(await new ScopeCounter().ReadAsync(scope, SimulatedRigol.Commands, CancellationToken.None));
        Assert.Single(scope.Asked);
    }

    // An oscilloscope with none answers nothing: waited for once, and never asked again.
    [Fact]
    public async Task One_that_does_not_answer_is_asked_once()
    {
        var scope = new FakeScope([null]);
        var counter = new ScopeCounter();

        Assert.Null(await counter.ReadAsync(scope, SimulatedRigol.Commands, CancellationToken.None));
        Assert.Null(await counter.ReadAsync(scope, SimulatedRigol.Commands, CancellationToken.None));
        Assert.Single(scope.Asked);
    }

    // Called off is called off - and says nothing of the oscilloscope.
    [Fact]
    public async Task Called_off_it_is_asked_again_the_next_time()
    {
        var scope = new FakeScope(null, "CHAN1", "50");
        var counter = new ScopeCounter();
        using var cancel = new CancellationTokenSource();
        Task<double?> reading = counter.ReadAsync(scope, SimulatedRigol.Commands, cancel.Token);
        cancel.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => reading);
        Assert.Equal(50, await counter.ReadAsync(scope, SimulatedRigol.Commands, CancellationToken.None));
    }
}
