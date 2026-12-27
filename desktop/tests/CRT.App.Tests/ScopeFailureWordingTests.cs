using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Why the oscilloscope's session ended, and the command it ended on (ScopeFailureWording).
public sealed class ScopeFailureWordingTests
{
    // The command a scope left unanswered is what tells a busy scope from a command it does not know.
    [Fact]
    public void A_failure_names_the_last_command_sent()
    {
        Assert.Equal(
            "The oscilloscope did not answer in time - the last command sent was \":WAVeform:SOURce?\"",
            ScopeFailureWording.WithLastSent(VirtualScopeWording.NoAnswerInTime, ":WAVeform:SOURce?"));
    }

    // Nothing sent yet, or a client that does not know: the reason alone, as before.
    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    public void With_no_command_known_the_reason_stands_alone(string lastSent)
    {
        Assert.Equal("gone", ScopeFailureWording.WithLastSent("gone", lastSent));
    }

    // The command as written, the line end it went out with left off.
    [Fact]
    public void The_command_is_said_without_its_line_end()
    {
        Assert.EndsWith("\"*IDN?\"", ScopeFailureWording.WithLastSent("gone", "*IDN?\r\n"), StringComparison.Ordinal);
    }
}
