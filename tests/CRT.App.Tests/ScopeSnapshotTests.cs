using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// What an oscilloscope is found with, and what differs afterwards (ScopeSnapshot) - read off a simulated DS2202A, compared
// setting by setting, a number as a number whatever its spelling.
public sealed class ScopeSnapshotTests
{
    [Theory]
    [InlineData("1.400000e+06", "1400000", true)]
    [InlineData("CHAN1", "chan1", true)]
    [InlineData("14000000", "1400000", false)]
    [InlineData("NORM", "RAW", false)]
    public void Two_answers_are_alike_as_numbers_or_words(string a, string b, bool alike)
    {
        Assert.Equal(alike, ScopeSnapshot.SameAnswer(a, b));
    }

    [Fact]
    public async Task A_scope_as_it_was_found_has_nothing_changed()
    {
        var rigol = new SimulatedRigol();

        ScopeSnapshot found = await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None);

        Assert.Equal("56000000", found.Settings[ScopeSnapshot.DepthSetting]);
        Assert.True(found.Running);
        Assert.Empty(found.ChangesTo(await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None)));
    }

    // Each setting not as found is said, as found and as now - and a scope stopped that was running.
    [Fact]
    public async Task What_differs_is_said_setting_by_setting()
    {
        var rigol = new SimulatedRigol();
        ScopeSnapshot found = await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None);

        await rigol.SendAsync(":ACQuire:MDEPth 14000", CancellationToken.None);
        await rigol.SendAsync(":TIMebase:SCALe 0.000001", CancellationToken.None);
        await rigol.SendAsync(":STOP", CancellationToken.None);

        Assert.Equal(
            [
                "Memory depth: 56000000 when found, 14000 now.",
                "Time per division: 5.000000e-06 when found, 0.000001 now.",
                "It was running, and is stopped now.",
            ],
            found.ChangesTo(await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None)));
    }

    // "Test deep capture" frames in "Edit my model" the commands that should have put back what differs (2026-12-05): each
    // setting's own, and "Run" for a scope it found running and left stopped.
    [Fact]
    public async Task What_differs_names_the_commands_that_set_it_back()
    {
        var rigol = new SimulatedRigol();
        ScopeSnapshot found = await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None);

        await rigol.SendAsync(":ACQuire:MDEPth 14000", CancellationToken.None);
        await rigol.SendAsync(":TIMebase:SCALe 0.000001", CancellationToken.None);
        await rigol.SendAsync(":STOP", CancellationToken.None);
        ScopeSnapshot now = await ScopeSnapshot.TakeAsync(rigol, SimulatedRigol.Commands, CancellationToken.None);

        Assert.Equal([ScopeCommand.SetMemoryDepth, ScopeCommand.SetTimeDiv, ScopeCommand.Run], found.CommandsSettingBack(now));
        Assert.Equal([ScopeCommand.Stop], now.CommandsSettingBack(now with { Running = true }));
        Assert.Empty(found.CommandsSettingBack(found));
    }
}
