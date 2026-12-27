using System.Collections.Generic;
using System.Net.Http;
using System.Security.Cryptography;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // *** THE LAUNCH CHECK-IN, AS IT TRAVELS (owner request, 2026-10-03: "so this should now be
    // fully handled by the backend server"). *** One small form CRT posts - once a day since CRT 4.1,
    // at every launch before it: the operating system, its version and the CPU, plus a "control"
    // field that must say "CRT", and since CRT 4.1 the day number (DayNumberField). The
    // CRT VERSION is not in the form - it is the request's User-Agent ("CRT 2026.10.0"), which is
    // how it has always been read. CRT builds the form with BuildForm, the server (CRT.Server's
    // CheckInFormReader) reads it with these names.
    //
    // *** THE FORM IS THE ONE CRT HAS ALWAYS SENT, UNCHANGED, ON PURPOSE. *** Every CRT already
    // installed posts exactly this to the old check-in address,
    // https://classic-repair-toolbox.dk/app-checkin/, and Apache forwards that address to the
    // server's route - so older CRTs keep counting, which only holds while these names, the "CRT"
    // control value and the User-Agent stay as they are. The day number is ADDED, never in place of
    // any of them, and a check-in without it is counted as before. CRT ignores the answer; ThanksAnswer is
    // the one check-ins have always been given, kept so old and new read alike in a log.
    // ###########################################################################################
    public static class CheckInContract
    {
        // The route, under "/api" - the server maps "/api/" + this, CRT posts to its service's "/api/" + this: the live service's for
        // a release, the test instance's for an alpha or a beta (CRT's AppConfig.CheckInUrl).
        public const string PathUnderApi = "usage/check-in";

        public const string ControlField = "control";
        public const string OsHighlevelField = "osHighlevel";
        public const string OsVersionField = "osVersion";
        public const string CpuField = "cpu";

        // ###########################################################################################
        // *** THE DAY NUMBER (owner request, 2026-12-12: "OK, do it" - to "Will that day-number fix, fix that it can
        // differentiate between two computers behind same IP/connection?"). *** A random number CRT 4.1 makes new each day
        // and sends with its check-in: the service stores no address, and told two installations apart only by their
        // internet connection and the setup they say they are, so two identical computers at home counted as one. With it
        // each counts once that day. It says nothing of who sent it, is never stored with the row, and as it is new every
        // day it links no day to the next. Optional: no CRT before 4.1 sends it, and the service counts those as before.
        // ###########################################################################################
        public const string DayNumberField = "dayNumber";

        // A day number is this many lower-case hexadecimal digits - 128 random bits.
        public const int DayNumberLength = 32;

        // What the control field must say - a check-in saying anything else has never been stored.
        public const string ControlValue = "CRT";

        // What the server answers, as the whole body, to a check-in it accepted.
        public const string ThanksAnswer = "Thanks for checking :-)";

        // ###########################################################################################
        // *** THE DAY A CHECK-IN COUNTS FOR: THE SERVER'S OWN DAY (code review, 2026-12-12). *** CRT
        // checks in at most once a day, and the server counts a sender once a day - on ITS local day,
        // the day the database's NOW() puts the row on and every Fun facts chart counts by. The box
        // keeps Danish time (CET, and CEST from the last Sunday of March to the last Sunday of October,
        // each change at 01:00 UTC - its zone file says "CET-1CEST,M3.5.0,M10.5.0/3"), so CRT works out
        // that day by the same rule rather than the UTC day: counted by the UTC day, a launch at 23:30
        // UTC and one at 00:10 UTC were two days to CRT and one to the server. Worked out here, not by
        // the time zones of the machine CRT runs on, which may know no Danish time.
        // ###########################################################################################
        public static DateOnly DayOf(DateTimeOffset moment)
        {
            DateTime utc = moment.UtcDateTime;

            bool isSummerTime =
                utc >= CheckInContract.LastSundayAtOneUtc(utc.Year, 3) &&
                utc < CheckInContract.LastSundayAtOneUtc(utc.Year, 10);

            return DateOnly.FromDateTime(utc.AddHours(isSummerTime ? 2 : 1));
        }

        // 01:00 UTC on the last Sunday of a month - when the EU's summer time starts (March) and ends (October).
        private static DateTime LastSundayAtOneUtc(int year, int month)
        {
            var lastDay = new DateTime(year, month, DateTime.DaysInMonth(year, month), 1, 0, 0, DateTimeKind.Utc);

            return lastDay.AddDays(-(int)lastDay.DayOfWeek);
        }

        // A new day number - see DayNumberField.
        public static string NewDayNumber() =>
            Convert.ToHexStringLower(RandomNumberGenerator.GetBytes(CheckInContract.DayNumberLength / 2));

        // Whether `value` is a day number as NewDayNumber makes one - the service counts a check-in by it only then.
        public static bool IsDayNumber(string? value)
        {
            if (value is not { Length: CheckInContract.DayNumberLength })
                return false;

            foreach (char digit in value)
            {
                if (digit is not ((>= '0' and <= '9') or (>= 'a' and <= 'f')))
                    return false;
            }

            return true;
        }

        // The form CRT sends - URL-encoded, as it always was, the day number last and only when there is one.
        public static FormUrlEncodedContent BuildForm(string osHighlevel, string osVersion, string cpu, string? dayNumber = null)
        {
            var fields = new List<KeyValuePair<string, string>>
            {
                new(CheckInContract.ControlField, CheckInContract.ControlValue),
                new(CheckInContract.OsHighlevelField, osHighlevel ?? string.Empty),
                new(CheckInContract.OsVersionField, osVersion ?? string.Empty),
                new(CheckInContract.CpuField, cpu ?? string.Empty)
            };

            if (!string.IsNullOrEmpty(dayNumber))
                fields.Add(new(CheckInContract.DayNumberField, dayNumber));

            return new FormUrlEncodedContent(fields);
        }
    }
}
