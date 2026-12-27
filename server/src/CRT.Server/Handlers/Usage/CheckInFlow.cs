using System.Net;
using System.Text;
using System.Text.Json;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Usage
{
    // ###########################################################################################
    // STORING A LAUNCH CHECK-IN (owner request, 2026-10-03) - POST /api/usage/check-in, and the old
    // check-in address older CRTs post to, through Apache. See CRT.Data's CheckInContract for the
    // form.
    //
    // *** THE RULES CHECK-INS HAVE ALWAYS BEEN STORED BY, KEPT. *** The table they go into
    // (crt_update) is read by the website's Fun facts page and a nightly statistics job, which
    // nothing here may surprise:
    //   - the VERSION is the User-Agent with any markup stripped and trimmed, and only one naming
    //     "CRT " and made of letters, digits and  ,.#()*[]!:/-  counts;
    //   - the control field must say exactly "CRT";
    //   - anything else is not stored (it used to be answered with an empty 200; this answers 400,
    //     which no CRT ever gets and none reads);
    //   - a check-in from a LOCAL network is the project owner's own machines, and is answered but
    //     NEVER stored - check-ins from "192.168." never were, and every Fun facts query filters
    //     them too.
    //     Unlike board views there is no setting to count them: the charts would drop them anyway.
    //     The outcome says so, so the endpoint can log it - the way the project owner sees their own
    //     test reach the server;
    //   - the COUNTRY is looked up in the list of countries on this server (CountryTableLookup) -
    //     the lookup board views use. A failed lookup costs the country (""), never the row - the
    //     charts then leave the row out, as they always have for a row with no country;
    //   - the operating system fields lose any markup, as they always have (the Fun facts page
    //     prints them), and are cut to the lengths board views keep.
    //
    // *** NO ADDRESS IS STORED (owner decision, 2026-12-12: option C - "How can we remove the IP
    // address from the 'ping home' feature, as this will make the explanation of privacy somehow
    // easier"). *** ipaddr is written empty; the address is used only to look up the country and to
    // count a sender once a day (CheckInsCountedToday), then forgotten. So a row stands for one
    // installation in use on its day: CRT 4.1 checks in at most once a day, and a sender's repeats
    // that day - every older CRT checks in at every launch - are answered and not stored, as is a
    // sender past the few one connection may count a day (CheckInsCountedToday.MostSendersPerConnection). The Fun
    // facts charts and the statistics job count a row with no address as one, and an older row by
    // its distinct address per day as before. A CRT 4.1 check-in is counted by its DAY NUMBER
    // (CheckInContract.DayNumberField, owner request, 2026-12-12), so two identical computers behind one
    // connection are two installations; the number is never stored.
    //
    // *** apiJson. *** It once held ip-api.com's WHOLE answer - city, region, postcode,
    // coordinates, internet provider. Nothing reads that column (checked on both sites' pages,
    // 2026-10-03), so a row holds only the country, in the shape it always had:
    // {"status":"success","countryCode":"DK","country":"Denmark"}, or "{}".
    // ###########################################################################################
    public static class CheckInFlow
    {
        // Check-ins one address may send an hour - CRT sends one per launch. In memory only; see
        // CheckInEndpoints.
        public const int MaxPerAddressPerHour = 60;

        public static async Task<CheckInOutcome> RecordAsync(
            CheckInRequest request,
            IPAddress? sender,
            ICountryLookup countries,
            ICheckInStore store,
            CheckInsCountedToday counted,
            DateOnly today,
            CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(request);
            ArgumentNullException.ThrowIfNull(countries);
            ArgumentNullException.ThrowIfNull(store);
            ArgumentNullException.ThrowIfNull(counted);

            string? version = CheckInRules.VersionFrom(request.UserAgent);

            if (version is null)
                return CheckInOutcome.Refused("The check-in does not say which version of CRT sent it.");

            if (!string.Equals(request.Control, CheckInContract.ControlValue, StringComparison.Ordinal))
                return CheckInOutcome.Refused("The check-in is not from CRT.");

            IPAddress? address = SenderAddress.PublicOrNull(sender);

            if (address is null)
                return CheckInOutcome.NotStoredFromLocalNetwork;

            string os = CheckInRules.Text(request.OsHighlevel, BoardViewRules.OsHighlevelLength);
            string osVersion = CheckInRules.Text(request.OsVersion, BoardViewRules.OsVersionLength);
            string cpu = CheckInRules.Text(request.Cpu, BoardViewRules.CpuLength);

            // The sender, as CheckInsCountedToday tells one from another: the day number CRT 4.1 sends, else its internet
            // connection - an IPv6 address's /56, a household's - and the setup it says it is (see its header). A day number not
            // shaped as CRT makes one is no day number: such a check-in is counted as an older CRT's, by connection and setup, so
            // nothing a sender writes there counts it more often than leaving it out would.
            string connection =
                Submissions.OscilloscopeModelFlows.ConnectionOf(address.ToString(), CheckInsCountedToday.Ipv6NetworkBits) ?? address.ToString();
            string setup = string.Join('\n', version, os, osVersion, cpu);
            string? dayNumber = CheckInContract.IsDayNumber(request.DayNumber) ? request.DayNumber : null;

            if (!counted.TryCount(connection, setup, dayNumber, today, out DateOnly countedOn))
                return CheckInOutcome.AlreadyCountedToday;

            try
            {
                CountryAnswer? country = await countries.LookupAsync(address, cancellationToken);

                var row = new CheckInRow(
                    version,
                    os,
                    osVersion,
                    cpu,
                    country?.Code ?? string.Empty,
                    country?.Name ?? string.Empty,
                    CheckInRules.ApiJson(country));

                await store.RecordAsync(row, cancellationToken);
            }
            catch
            {
                // Not stored, so not counted: the sender's next check-in today is. (Two of one sender's check-ins
                // at the same moment - two CRTs before 4.1 of one setup behind one connection launched together, or
                // a CRT 4.1's check-in and its sending again with the same day number - and this one refused by the
                // database: the other was answered as counted, so neither is stored and that installation has no row
                // that day. Accepted - it takes both at once AND the database failing.)
                counted.Forget(connection, setup, dayNumber, countedOn);
                throw;
            }

            return CheckInOutcome.Stored;
        }
    }

    // The check-in as the form and its headers carried it, before any rule is applied. DayNumber is null from every CRT before 4.1.
    public sealed record CheckInRequest(string? UserAgent, string? Control, string? OsHighlevel, string? OsVersion, string? Cpu, string? DayNumber = null);

    // ###########################################################################################
    // What became of a check-in. Refused carries why; Stored is a row written; NotStoredFromLocalNetwork
    // is one from the server's own network, accepted and not written; AlreadyCountedToday is a
    // sender's repeat on the same day, accepted and not written (see CheckInFlow's header).
    // ###########################################################################################
    public sealed record CheckInOutcome(bool IsRefused, string? Reason, bool IsStored, bool IsFromLocalNetwork, bool IsAlreadyCountedToday = false)
    {
        public static readonly CheckInOutcome Stored = new(false, null, true, false);

        public static readonly CheckInOutcome NotStoredFromLocalNetwork = new(false, null, false, true);

        public static readonly CheckInOutcome AlreadyCountedToday = new(false, null, false, false, IsAlreadyCountedToday: true);

        public static CheckInOutcome Refused(string reason) => new(true, reason, false, false);
    }

    // ###########################################################################################
    // The check-in's text rules, one method each - pure, so each is tested on its own.
    // ###########################################################################################
    public static class CheckInRules
    {
        // The characters a version may hold besides ASCII letters and digits - the pattern
        // check-ins have always been held to, [a-zA-Z0-9 ,.#()*\[\]!:\/-].
        private const string VersionPunctuation = " ,.#()*[]!:/-";

        // ###########################################################################################
        // The CRT version a User-Agent names ("CRT 2026.10.0"), or null when it is not one a
        // check-in has ever been stored with: blank, without "CRT " (any case), with a character
        // outside the pattern, or longer than crt_board_views keeps a version.
        // ###########################################################################################
        public static string? VersionFrom(string? userAgent)
        {
            string version = CheckInRules.StripTags(userAgent ?? string.Empty).Trim();

            if (version.Length == 0 || version.Length > BoardViewRules.VersionLength)
                return null;

            if (!version.Contains("CRT ", StringComparison.OrdinalIgnoreCase))
                return null;

            foreach (char character in version)
            {
                if (!char.IsAsciiLetterOrDigit(character) && !CheckInRules.VersionPunctuation.Contains(character))
                    return null;
            }

            return version;
        }

        // A form field as stored: markup stripped, then cut to `maxLength` (BoardViewRules.Clip -
        // trimmed, no control characters, never half a character), and "" rather than null.
        public static string Text(string? value, int maxLength) =>
            BoardViewRules.Clip(CheckInRules.StripTags(value ?? string.Empty), maxLength) ?? string.Empty;

        // ###########################################################################################
        // Markup stripped the way check-ins always have been, as far as it matters here: a "<" that
        // opens a tag removes everything up to the next ">", or to the end when there is none. A
        // "<" followed by a space, or last in the text, opens nothing and is kept ("5 < 6").
        // ###########################################################################################
        public static string StripTags(string value)
        {
            ArgumentNullException.ThrowIfNull(value);

            var text = new StringBuilder(value.Length);
            int index = 0;

            while (index < value.Length)
            {
                if (value[index] == '<' && index + 1 < value.Length && !char.IsWhiteSpace(value[index + 1]))
                {
                    int end = value.IndexOf('>', index + 1);

                    if (end < 0)
                        break;

                    index = end + 1;
                    continue;
                }

                text.Append(value[index]);
                index++;
            }

            return text.ToString();
        }

        // What the row's apiJson holds - see CheckInFlow's header.
        public static string ApiJson(CountryAnswer? country) =>
            country is null
                ? "{}"
                : JsonSerializer.Serialize(new { status = "success", countryCode = country.Code, country = country.Name });
    }
}
