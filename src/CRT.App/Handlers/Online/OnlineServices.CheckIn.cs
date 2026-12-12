using CRT;
using Handlers.DataHandling;
using System;
using System.Globalization;
using System.Net.Http;
using System.Threading.Tasks;

namespace Handlers.OnlineHandling
{
    // ###########################################################################################
    // OnlineServices' LAUNCH CHECK-IN, in a part of its own (code review, 2026-12-12): what the Wiki's "Information collected"
    // page says of it is held to this file by the Stop hook remind-wiki-mirror.sh, which the rest of OnlineServices - the data
    // sync, the manifest's checks, the downloads - would set off at every change. The machine it describes is the main part's
    // DescribeMachine, shared with the board views.
    // ###########################################################################################
    public static partial class OnlineServices
    {
        // ###########################################################################################
        // The launch check-in (CRT.Data's CheckInContract): the app version - as the User-Agent -
        // and the OS details, to CRT.Server, which stores them for the Fun facts page. Runs
        // silently - failures are only logged, and the answer is not used.
        //
        // *** ONLY WHILE "Send anonymous usage statistics" IS CHECKED (owner request, 2026-12-12: an opt-out in the
        // "Configuration" tab, "like I need to do for the iPhone app"). *** Unchecked, nothing is sent - the board views neither
        // (BoardViewReporter).
        //
        // *** AT MOST ONCE A DAY (owner decision, 2026-12-12: option C). *** The service stores no address since then, so a check-in
        // can no longer be told from another by who sent it: one a day per installation is what lets a day's check-ins count the
        // installations in use that day. The day of the last one the service ANSWERED - the server's own day, Danish time (CRT.Data's
        // CheckInContract.DayOf) - is kept (UserSettings.LastCheckInDay), so a launch with no connection tries again at the next
        // launch. The service counts a sender's repeats once a day too (CRT.Server's CheckInFlow), for the CRTs from before this
        // that check in at every launch.
        //
        // *** WITH THE DAY'S NUMBER (owner request, 2026-12-12). *** A random number made new each day and kept until the service
        // answers (UserSettings.CheckInDayNumberForAsync, NoteCheckedIn; CheckInContract.DayNumberField) - none when the settings
        // cannot keep it, as a new one at every launch would count as a new installation each time: two identical computers behind
        // one internet connection send different ones and count as two, and a check-in sent again that day, its answer lost, sends
        // the same one and counts once. Never logged - the log is sent with feedback - and let go of once answered, as the settings
        // file can be sent with feedback too.
        // ###########################################################################################
        public static Task CheckInVersionAsync() => OnlineServices.CheckInVersionAsync(OnlineServices.PostCheckInAsync, DateTimeOffset.UtcNow);

        // The check-in with the sending and the moment handed in - the test seam. True when it was sent; the HTTP status is what
        // `post` answers.
        internal static async Task<bool> CheckInVersionAsync(Func<FormUrlEncodedContent, Task<int>> post, DateTimeOffset now)
        {
            ArgumentNullException.ThrowIfNull(post);

            if (!UserSettings.SendUsageStatistics)
            {
                Logger.Info("No online check-in - \"Send anonymous usage statistics\" is unchecked");
                return false;
            }

            string today = OnlineServices.CheckInDayOf(now);

            if (string.Equals(UserSettings.LastCheckInDay, today, StringComparison.Ordinal))
            {
                Logger.Info($"No online check-in - CRT checked in already today [{today}] (the server's day), and checks in once a day");
                return false;
            }

            try
            {
                (string osHighLevel, string osVersion, string cpu) = OnlineServices.DescribeMachine();
                // None when it could not be kept: the service then counts the check-in by connection and setup.
                string? dayNumber = await UserSettings.CheckInDayNumberForAsync(today);

                // Unchecked while the number was being written (code review, 2026-12-12): nothing is sent after all.
                if (!UserSettings.SendUsageStatistics)
                {
                    Logger.Info("No online check-in - \"Send anonymous usage statistics\" was unchecked as it was about to be sent");
                    return false;
                }

                using FormUrlEncodedContent form = CheckInContract.BuildForm(osHighLevel, osVersion, cpu, dayNumber);
                int status = await post(form);
                Logger.Info($"Online check-in completed:");
                Logger.Info($"    HTTP:[{status}]");
                Logger.Info($"    Sent:[{osHighLevel}]");
                Logger.Info($"    Sent:[{osVersion}]");
                Logger.Info($"    Sent:[{cpu}]");
                Logger.Info(dayNumber is null
                    ? "    Sent:[no day number - the settings could not be kept]"
                    : $"    Sent:[the day number of {today}]");

                // Answered: today's is done, and its day number let go of. Anything else (the service down, a proxy's error page)
                // is tried again next launch, with the same number.
                if (status is >= 200 and < 300)
                    UserSettings.NoteCheckedIn(today);

                return true;
            }
            catch (Exception ex)
            {
                Logger.Warning($"Online check-in failed: [{ex.Message}]");
                return false;
            }
        }

        // The day a check-in counts for, as kept in UserSettings.LastCheckInDay: the day the server counts it on, "2026-12-12"
        // (CheckInContract.DayOf - code review, 2026-12-12: the UTC day was two days to CRT where the server saw one).
        internal static string CheckInDayOf(DateTimeOffset now) =>
            CheckInContract.DayOf(now).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

        // The check-in's form to CRT.Server, the version as the User-Agent - the HTTP status answered.
        private static async Task<int> PostCheckInAsync(FormUrlEncodedContent form)
        {
            using var http = new HttpClient { Timeout = AppConfig.ApiTimeout };
            http.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", OnlineServices.UserAgent);

            using var response = await http.PostAsync(AppConfig.CheckInUrl, form);
            _ = await response.Content.ReadAsStringAsync();
            return (int)response.StatusCode;
        }
    }
}
