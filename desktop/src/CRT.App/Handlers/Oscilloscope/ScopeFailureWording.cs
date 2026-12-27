namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHY THE SESSION ENDED, AND THE COMMAND IT ENDED ON (owner report, 2026-12-04: "the scope is not available, though I think it
    // did show as available when launching the application" - the log said only "The oscilloscope did not answer in time"): the
    // output names the last command written, the one a scope left unanswered or the one it closed the connection on.
    // ###########################################################################################
    public static class ScopeFailureWording
    {
        // `reason`, and the last command sent when it is known (IScopeClient.LastSent).
        public static string WithLastSent(string reason, string lastSent) =>
            string.IsNullOrWhiteSpace(lastSent) ? reason : $"{reason} - the last command sent was \"{lastSent.Trim()}\"";
    }
}
