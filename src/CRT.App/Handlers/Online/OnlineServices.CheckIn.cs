using CRT;
using Handlers.DataHandling;
using System;
using System.Globalization;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.OnlineHandling
{
    // ###########################################################################################
    // OnlineServices' DAILY CHECK-IN - at launch, and again on each later day CRT stays open - in a part of its own (code review,
    // 2026-12-12): what the Wiki's "Information collected" page says of it is held to this file by the Stop hook
    // remind-wiki-mirror.sh, which the rest of OnlineServices - the data sync, the manifest's checks, the downloads - would set
    // off at every change. The machine it describes is the main part's DescribeMachine, shared with the board views.
    // ###########################################################################################
    public static partial class OnlineServices
    {
        // ###########################################################################################
        // The check-in (CRT.Data's CheckInContract): the app version - as the User-Agent -
        // and the OS details, to CRT.Server, which stores them for the Fun facts page. Runs
        // silently - failures are only logged, and the answer is not used.
        //
        // *** A RELEASE CHECKS IN TO THE LIVE SERVICE, AN ALPHA OR A BETA TO THE TEST INSTANCE (owner decision, 2026-12-14;
        // AppConfig.CheckInUrl) *** - whose database the Fun facts page never reads. Each keeps its own day and day number
        // (UserSettings.LastCheckInDay), so a computer running both checks in to both.
        //
        // *** ONLY WHILE "Send anonymous usage statistics" IS CHECKED (owner request, 2026-12-12: an opt-out in the
        // "Configuration" tab, "like I need to do for the iPhone app"). *** Unchecked, nothing is sent - the board views neither
        // (BoardViewReporter).
        //
        // *** AT MOST ONCE A DAY (owner decision, 2026-12-12: option C). *** The service stores no address since then, so a check-in
        // can no longer be told from another by who sent it: one a day per installation is what lets a day's check-ins count the
        // installations in use that day. The day of the last one the service ANSWERED - the server's own day, Danish time (CRT.Data's
        // CheckInContract.DayOf) - is kept (UserSettings.LastCheckInDay), so a check-in with no connection is tried again at the
        // next look or launch. The service counts a sender's repeats once a day too (CRT.Server's CheckInFlow), for the CRTs from
        // before this that check in at every launch.
        //
        // *** WITH THE DAY'S NUMBER (owner request, 2026-12-12). *** A random number made new each day and kept until the service
        // answers (UserSettings.CheckInDayNumberForAsync, NoteCheckedIn; CheckInContract.DayNumberField) - none when the settings
        // cannot keep it, as a new one at every launch would count as a new installation each time: two identical computers behind
        // one internet connection send different ones and count as two, and a check-in sent again that day, its answer lost, sends
        // the same one and counts once. Never logged - the log is sent with feedback - and let go of once answered, as the settings
        // file can be sent with feedback too.
        //
        // *** AND AGAIN ON EACH LATER DAY CRT IS LEFT OPEN (owner request, 2026-12-12: "What happens if the application is actually
        // never closed, but it is sitting opened on a machine that goes to sleep - will it then count for the next day?" - it did
        // not; it checked in at launch alone). *** CheckInEachDayWhileRunningAsync looks every AppConfig.CheckInLooksAgainEvery
        // whether the server's day has moved on since the last check-in answered, and checks in if so. A short look repeated, never
        // a timer set to fire at midnight: .NET's timers count only the time the computer is AWAKE (on Windows the unbiased
        // interrupt time, on Linux and macOS a monotonic clock that stops in sleep), so one set for "eight hours from now" before a
        // night's sleep fires eight waking hours later. Each look reads the wall clock, so a computer woken from sleep checks in
        // within one interval of waking - and a look that finds no network yet, as right after waking, is not noted, so the next
        // one tries again with the same day number.
        // ###########################################################################################
        public static Task CheckInVersionAsync() => OnlineServices.CheckInVersionAsync(OnlineServices.PostCheckInAsync, DateTimeOffset.UtcNow);

        // ###########################################################################################
        // The check-in again on each later day CRT stays open (see above), started once the launch check-in has been. Runs until
        // CRT closes, on the thread it was started on - the UI thread, as the launch check-in - and never throws: nothing waits on it.
        // ###########################################################################################
        public static async Task CheckInEachDayWhileRunningAsync()
        {
            try
            {
                using var timer = new PeriodicTimer(AppConfig.CheckInLooksAgainEvery);

                while (await timer.WaitForNextTickAsync())
                    await OnlineServices.CheckInIfDueAsync(OnlineServices.PostCheckInAsync, DateTimeOffset.UtcNow);
            }
            catch (Exception ex)
            {
                Logger.Warning($"The daily online check-in stopped, and CRT checks in again only at its next launch: [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // One look of CheckInEachDayWhileRunningAsync, the sending and the moment handed in - the test seam. The check-in when one
        // is due, else NOTHING - not even a line in the log, as the look comes 96 times a day and all but one find the day's
        // check-in done. True when one was sent.
        //
        // *** NO LOOK SENDS IN THE HALF HOUR EITHER SIDE OF MIDNIGHT, AppConfig.CheckInLooksKeepFromMidnight (code review loop,
        // 2026-12-12, rounds 1, 2 and 4). *** The day is worked out from this computer's clock, and the server counts a check-in on
        // ITS day: a clock five minutes fast, and the first look after midnight - which a CRT left open makes EVERY night - reached
        // the server still on the old day, with the new day's number, so it was counted twice on the old day and not at all on the
        // new one; a clock running slow did the same the other way, a look just before its midnight counted on the server's next
        // day, and the next day's look on top of it (round 4). Kept half an hour away, a clock up to that far off never straddles
        // midnight. In that hour a look sends NOTHING - never the old day's check-in after midnight either (round 2: the server
        // counted it on the new day, and the new day's half an hour later made two; after a launch in that half hour it took the
        // day kept back to the old one, and the next look sent a third) - and after it the look checks in for the day it is. A
        // launch is not held back: one just after midnight counts for the new day, as it always has. The hour is round midnight in
        // DENMARK - the server's day, CheckInContract.DayOf - by this computer's clock, never the computer's own midnight: in New
        // York it is 17:30 to 18:30.
        //
        // *** AND A LOOK THAT WOULD SEND TAKES WHAT ANOTHER COPY OF CRT DID FIRST (code review loop, rounds 3 and 4). *** Each copy
        // keeps the settings it read at launch, so two left open each checked in every day; the settings file is read again before
        // a look sends (UserSettings.ReadCheckInOnDisk - only then, so once a day and at a retry), and another copy's check-in of
        // the day, the day number it kept, or "Send anonymous usage statistics" unchecked there, is taken.
        // ###########################################################################################
        internal static async Task<bool> CheckInIfDueAsync(Func<FormUrlEncodedContent, Task<int>> post, DateTimeOffset now)
        {
            // Unchecked in another copy, looked for at every look (round 5 - UserSettings.IsUsageStatisticsUncheckedOnDisk).
            if (UserSettings.SendUsageStatistics && await Task.Run(UserSettings.IsUsageStatisticsUncheckedOnDisk))
            {
                OnlineServices.TakeUsageStatisticsUncheckedElsewhere();
                return false;
            }

            string today = OnlineServices.CheckInDayOf(now);
            bool nearMidnight =
                !string.Equals(OnlineServices.CheckInDayOf(now - AppConfig.CheckInLooksKeepFromMidnight), today, StringComparison.Ordinal)
                || !string.Equals(OnlineServices.CheckInDayOf(now + AppConfig.CheckInLooksKeepFromMidnight), today, StringComparison.Ordinal);

            if (nearMidnight || !OnlineServices.IsCheckInDue(now))
                return false;

            if (await Task.Run(UserSettings.ReadCheckInOnDisk) is { } onDisk)
            {
                if (onDisk.UsageStatisticsUnchecked)
                {
                    OnlineServices.TakeUsageStatisticsUncheckedElsewhere();
                    return false;
                }

                UserSettings.TakeCheckInOnDisk(today, onDisk);
            }

            return OnlineServices.IsCheckInDue(now) && await OnlineServices.CheckInVersionAsync(post, now);
        }

        // "Send anonymous usage statistics" unchecked in another copy of CRT, taken here (code review loops, rounds 4 and 5): no
        // check-in, and the board views waiting thrown away as the "Configuration" tab's box does it - nothing recorded before is
        // sent after. The box itself shows it the next time the tab is shown (TabConfiguration.ShowSendUsageStatisticsAsItIs).
        private static void TakeUsageStatisticsUncheckedElsewhere()
        {
            if (UserSettings.TakeUsageStatisticsUnchecked())
                BoardViewReporter.ForgetWaiting();
        }

        // Whether a check-in is due at `now`: usage statistics checked, no check-in answered on the server's day of `now`, and none
        // being sent already.
        internal static bool IsCheckInDue(DateTimeOffset now) =>
            UserSettings.SendUsageStatistics
            && !string.Equals(UserSettings.LastCheckInDay, OnlineServices.CheckInDayOf(now), StringComparison.Ordinal)
            && Volatile.Read(ref _checkInUnderWay) == 0;

        // ###########################################################################################
        // 1 while a check-in is being sent - so a look of CheckInEachDayWhileRunningAsync coming while the launch's check-in, or the
        // look before it, still waits for its answer (a slow connection, AppConfig.ApiTimeout) sends no second one: the same day
        // number, so the service would count it once, but nothing is gained by sending it.
        // ###########################################################################################
        private static int _checkInUnderWay;

        // ###########################################################################################
        // The server's day a check-in nobody answered was last logged IN FULL on, or null (2026-12-12; code review loop, round 1).
        // The first of a day is said in full - a failure as a WARNING, an answer that is not one (the service down, a proxy's error
        // page) as the block every check-in logs - and every later one that day in one line of information: with the look every 15
        // minutes, a computer without a connection all day listed some 96 warnings in "Errors and warnings", and a service down for
        // a day had every open CRT write some 670 lines into its log - and nobody at the keyboard needs to do anything about either.
        // ###########################################################################################
        private static string? _unansweredSaidOnDay;

        // ###########################################################################################
        // The server's day the day number could not be kept on this run, or null (code review loop, 2026-12-12, round 1): that day
        // no other is made - each try writes the settings at once, and a settings file that cannot be written raised "Something
        // went wrong" at every look of a CRT left open offline. A check-in without one is counted by connection and setup, as the
        // first try that day already was - unless a number for the day is kept after all, another copy's taken from the file
        // (round 4): that one is sent, as only MAKING one writes.
        // ###########################################################################################
        private static string? _dayNumberNotKeptOn;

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

            if (Interlocked.Exchange(ref _checkInUnderWay, 1) == 1)
            {
                Logger.Info("No online check-in - one is being sent already");
                return false;
            }

            try
            {
                (string osHighLevel, string osVersion, string cpu) = OnlineServices.DescribeMachine();

                // None when it could not be kept: the service then counts the check-in by connection and setup.
                string? dayNumber = null;

                if (!string.Equals(_dayNumberNotKeptOn, today, StringComparison.Ordinal) || UserSettings.KeepsDayNumberFor(today))
                {
                    dayNumber = await UserSettings.CheckInDayNumberForAsync(today);

                    if (dayNumber is null)
                        _dayNumberNotKeptOn = today;
                }

                // Unchecked while the number was being written (code review, 2026-12-12): nothing is sent after all.
                if (!UserSettings.SendUsageStatistics)
                {
                    Logger.Info("No online check-in - \"Send anonymous usage statistics\" was unchecked as it was about to be sent");
                    return false;
                }

                using FormUrlEncodedContent form = CheckInContract.BuildForm(osHighLevel, osVersion, cpu, dayNumber);
                int status = await post(form);
                bool answered = status is >= 200 and < 300;

                if (!answered && OnlineServices.UnansweredSaidAlready(today))
                {
                    Logger.Info($"Online check-in not answered again (HTTP [{status}]), tried again at the next look or launch");
                }
                else
                {
                    // "Completed" only of one the service answered (code review loop, round 2): one it did not is tried again.
                    Logger.Info(answered ? "Online check-in completed:" : "Online check-in not answered, tried again at the next look or launch:");
                    Logger.Info($"    HTTP:[{status}]");
                    Logger.Info($"    Sent:[{osHighLevel}]");
                    Logger.Info($"    Sent:[{osVersion}]");
                    Logger.Info($"    Sent:[{cpu}]");
                    Logger.Info(dayNumber is null
                        ? "    Sent:[no day number - the settings could not be kept]"
                        : $"    Sent:[the day number of {today}]");
                }

                // Answered: today's is done, and its day number let go of. Anything else (the service down, a proxy's error page)
                // is tried again at the next look or launch, with the same number.
                if (answered)
                    UserSettings.NoteCheckedIn(today);

                return true;
            }
            catch (Exception ex)
            {
                if (OnlineServices.UnansweredSaidAlready(today))
                    Logger.Info($"Online check-in failed again, tried again at the next look or launch: [{ex.Message}]");
                else
                    Logger.Warning($"Online check-in failed: [{ex.Message}]");

                return false;
            }
            finally
            {
                Volatile.Write(ref _checkInUnderWay, 0);
            }
        }

        // ###########################################################################################
        // What the check-in remembers for the run - the days of _unansweredSaidOnDay and _dayNumberNotKeptOn, and one under way -
        // forgotten, for a test's finally (code review loop, round 3): left behind, they changed what the next test in xunit's random
        // order logged and sent.
        // ###########################################################################################
        internal static void ForgetCheckInRunStateForTests()
        {
            _unansweredSaidOnDay = null;
            _dayNumberNotKeptOn = null;
            Volatile.Write(ref _checkInUnderWay, 0);
        }

        // Whether a check-in nobody answered was said in full already on `today` - and, if not, it is from now on (see
        // _unansweredSaidOnDay).
        private static bool UnansweredSaidAlready(string today)
        {
            if (string.Equals(_unansweredSaidOnDay, today, StringComparison.Ordinal))
                return true;

            _unansweredSaidOnDay = today;
            return false;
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
