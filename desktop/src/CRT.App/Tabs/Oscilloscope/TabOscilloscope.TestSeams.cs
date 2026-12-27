using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // Test seams for the oscilloscope command sequencing.
    //
    // Same convention as the two TabSchematics seam files. What is worth testing in this tab is
    // the SEQUENCING - which SCPI commands a palette sends, in what order, which of them expect a
    // response, and what the tab does with the values that come back. That was untestable because
    // every path took a concrete ScopeScpiClient, which opens a TCP socket.
    //
    // ScopeScpiClient now implements IScopeClient and the tab's methods take the interface, so a
    // fake can answer with canned responses and no scope has to be on the network. The real client
    // stays deliberately uncovered - it is an I/O boundary, and .claude/CLAUDE.md lists it as such.
    //
    // AppendOutputLine, which ExecutePaletteAsync calls throughout, only appends to a buffered list
    // and defers the actual TextBox write to the dispatcher, so it is safe to run headlessly and
    // the log it produces is itself assertable - via StartRecordingOutputLinesForTests and
    // RecordedOutputLinesForTests, NOT by reading the flush queue, which drains on a timer.
    //
    // Part of the TabOscilloscope partial class.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        // The selection snapshot the background workers take - from whatever thread calls it.
        internal (string Host, int Port) TakeSelectionSnapshotForTests()
        {
            var snapshot = this.CreateOscilloscopeSelectionSnapshot();
            return (snapshot.Host, snapshot.Port);
        }

        // As if "Connect to oscilloscope" had gone through - the flag alone, no socket is opened.
        internal void MarkSessionEstablishedForTests() => this.thisHasEstablishedOscilloscopeSession = true;

        // ###########################################################################################
        // As if "Connect to oscilloscope" had gone through with `client` - a fake answering as a scope would - its first ping
        // not answered yet, automatic connect as `autoConnect` says, so "Try it" runs its whole way, session handling included.
        // ###########################################################################################
        internal void UseConnectedClientForTests(IScopeClient client, bool autoConnect = false)
        {
            this.thisConnectedScopeClient = client;
            this.thisHasEstablishedOscilloscopeSession = true;
            this.thisHasSeenEstablishedOscilloscopeSession = true;
            this.thisLastOscilloscopeConnectionState = null;
            this.thisShouldAutoReconnectEstablishedOscilloscopeSession = autoConnect;
        }

        internal bool IsSessionEstablishedForTests => this.thisHasEstablishedOscilloscopeSession;

        // ###########################################################################################
        // Runs one command palette against the supplied client - the real ExecutePaletteAsync, with
        // only the client swapped for a fake.
        // ###########################################################################################
        internal Task ExecutePaletteForTestsAsync(
            IScopeClient scopeClient,
            OscilloscopeEntry oscilloscope,
            ScopeCommandPalette palette,
            CancellationToken cancellationToken = default) =>
            this.ExecutePaletteAsync(scopeClient, oscilloscope, palette, cancellationToken);

        // "Run full test suite" over what the model triggers on - the trigger mode and every palette of what it triggers on, in the suite's
        // order, as the suite runs them (RunSuitePalettesAsync), its boxes framed as it goes.
        internal async Task RunSuiteOnWhatItTriggersOnForTestsAsync(IScopeClient scopeClient, OscilloscopeEntry oscilloscope)
        {
            this.StartTestMarks(oscilloscope.Brand, oscilloscope.SeriesOrModel);
            this.thisMarkingSuite = true;

            try
            {
                await this.RunSuitePalettesAsync(
                    scopeClient,
                    oscilloscope,
                    ScopeCommandPaletteDefinitions.GetFullCommandPaletteExecutionOrder().Where(palette =>
                        palette == ScopeCommandPalette.QueryTriggerMode ||
                        ScopeTriggerTypes.All.Contains(ScopeCommandPaletteDefinitions.GetCommands(palette)[0])),
                    CancellationToken.None);
            }
            finally
            {
                this.thisMarkingSuite = false;
            }
        }

        // The same, as a step of "Run full test suite" - its commands' boxes framed as it goes (NoteSuiteCommand).
        internal async Task ExecutePaletteAsSuiteForTestsAsync(IScopeClient scopeClient, OscilloscopeEntry oscilloscope, ScopeCommandPalette palette)
        {
            this.StartTestMarks(oscilloscope.Brand, oscilloscope.SeriesOrModel);
            this.thisMarkingSuite = true;

            try
            {
                await this.ExecutePaletteAsync(scopeClient, oscilloscope, palette, CancellationToken.None);
            }
            finally
            {
                this.thisMarkingSuite = false;
            }
        }

        // Every line AppendOutputLine produced since recording was switched on, in order, and never
        // drained.
        //
        // This exists rather than reading thisPendingOutputLines directly because that buffer is the
        // UI's FLUSH QUEUE: FlushPendingOutputLinesAsync clears it 40ms after the first line lands.
        // A test asserting on it is therefore racing a timer it does not control - the palette run
        // it awaits pumps the dispatcher, so on a loaded runner the flush can fire mid-run and the
        // test reads an empty list. Recording into a list nothing clears removes the race entirely.
        //
        // Null unless StartRecordingOutputLinesForTests has been called, so the shipping app
        // allocates nothing and keeps no unbounded log.
        private List<string>? thisRecordedOutputLinesForTests;

        // ###########################################################################################
        // Starts capturing output lines for assertion, discarding anything recorded before now.
        // ###########################################################################################
        internal void StartRecordingOutputLinesForTests()
        {
            lock (this.thisPendingOutputLinesLock)
            {
                this.thisRecordedOutputLinesForTests = new List<string>();
            }
        }

        // The debug/info log the palette run produced, in order. Read under the same lock the
        // producer uses, since ExecutePaletteAsync can append from a background continuation.
        internal IReadOnlyList<string> RecordedOutputLinesForTests
        {
            get
            {
                lock (this.thisPendingOutputLinesLock)
                {
                    return this.thisRecordedOutputLinesForTests is null
                        ? new List<string>()
                        : new List<string>(this.thisRecordedOutputLinesForTests);
                }
            }
        }

        // The three values the tab caches from query responses, and which its Set* commands then
        // send back. Null until a query has populated them.
        internal double? LastTriggerLevelVoltsForTests => this.thisLastTriggerLevelVolts;

        internal double? LastTimeDivSecondsForTests => this.thisLastTimeDivSeconds;

        internal double? LastVoltsDivVoltsForTests => this.thisLastVoltsDivVolts;

        internal void SetLastTriggerLevelVoltsForTests(double? volts) =>
            this.thisLastTriggerLevelVolts = volts;

        internal void SetLastTimeDivSecondsForTests(double? seconds) =>
            this.thisLastTimeDivSeconds = seconds;

        internal void SetLastVoltsDivVoltsForTests(double? volts) =>
            this.thisLastVoltsDivVolts = volts;
    }
}
