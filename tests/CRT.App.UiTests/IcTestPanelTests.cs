using Avalonia.Threading;
using CRT;
using Handlers.IcTesting;

namespace ClassicRepairToolbox.Tests.Ui;

// The component info window's IC test panel (IcTestPanel.axaml.cs).
[Collection("HeadlessUi")]
public sealed class IcTestPanelTests
{
    // ###########################################################################################
    // *** HIDDEN OR GONE, THE PANEL STOPS ITS TEST (code review, 2026-12-07). *** Only the panel's own "Close" called a run off:
    // another component shown hid the panel, and the window closing went, while minipro went on driving the programmer - up to
    // two minutes for a full set - so the next chip's test met a programmer still busy.
    // ###########################################################################################
    [Fact]
    public async Task Stopping_the_panel_calls_its_running_test_off()
    {
        await UiTest.RunAsync(async () =>
        {
            var runner = new WaitingRunner();
            var panel = new IcTestPanel { RunnerOverrideForTests = () => runner };
            panel.Load(Entry(), "U1");

            panel.RunForTests();
            Dispatcher.UIThread.RunJobs();
            CancellationToken running = await runner.Started.Task;
            Assert.False(running.IsCancellationRequested);

            panel.Stop();

            Assert.True(running.IsCancellationRequested);
        });
    }

    private static IcTestEntry Entry() => new()
    {
        Id = "74LS00",
        DeviceName = "74LS00",
        Kind = "logic-combinational",
        Support = "testable",
        Coverage = "exhaustive",
        PinCount = 14,
        Voltage = 5,
        Vectors = ["LLHLLHGHLLHLLV"],
        VectorCount = 1,
    };

    // A programmer that answers only once the run is called off.
    private sealed class WaitingRunner : IMiniproRunner
    {
        public TaskCompletionSource<CancellationToken> Started { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public string? ResolveBinary() => "minipro (waiting)";

        public async Task<MiniproRunResult> RunAsync(IReadOnlyList<string> args, IProgress<string>? output, CancellationToken ct)
        {
            this.Started.TrySetResult(ct);
            await Task.Delay(Timeout.Infinite, ct);
            throw new InvalidOperationException("not reached");
        }
    }
}
