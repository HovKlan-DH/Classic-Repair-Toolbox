namespace CRT.Server.Handlers.Usage
{
    // ###########################################################################################
    // Where launch check-ins are kept - `crt_update`, the table check-ins were written to long
    // before 2026-10-03. NOT one of this service's tables: no migration creates it; the project
    // owner moved it into crt_review by hand (2026-09-27) with crt_statistics and crt_versions, and
    // the website's Fun facts page and a nightly statistics job read it. So a row must look exactly
    // like the rows already there - see CheckInFlow.
    //
    // The seam CheckInFlow is tested through: MySqlCheckInStore is the real one, an untested I/O
    // boundary like the other MySql* stores; the tests' fake keeps rows in a list.
    // ###########################################################################################
    public interface ICheckInStore
    {
        Task RecordAsync(CheckInRow row, CancellationToken cancellationToken = default);

        // ###########################################################################################
        // Per version text, the installations on its busiest day and every check-in, from the start
        // of `firstDay` (a UTC day) until now - for Account > "API usage" (2026-10-04), the same whole
        // UTC days the route calls beside them are counted over. A day's installations are its rows
        // with no address plus its distinct addresses among older rows (CheckInFlow stores none since
        // 2026-12-12, and a row stands for one installation on its day). Counted in the database.
        // ###########################################################################################
        Task<IReadOnlyList<CheckInLaunchRow>> CountLaunchesAsync(DateOnly firstDay, CancellationToken cancellationToken = default);
    }

    // ###########################################################################################
    // One row of crt_update, as the flow decided it. Every text is a string, never null - one was
    // always written ("" for anything missing), so a column that is NOT NULL keeps working.
    // The time, versionMajor and ipaddr are not here: the store writes NOW(), 2 and "" - NO ADDRESS
    // since 2026-12-12 (owner decision: option C; CheckInFlow says why).
    //
    //   Version    - the User-Agent, "CRT 2026.10.0".
    //   ApiJson    - what the country lookup answered, as JSON; "{}" when it found nothing.
    // ###########################################################################################
    public sealed record CheckInRow(
        string Version,
        string OsHighlevel,
        string OsVersion,
        string Cpu,
        string CountryCode,
        string CountryName,
        string ApiJson);
}
