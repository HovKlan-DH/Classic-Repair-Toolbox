using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace CRT.Mobile.Data;

// ###########################################################################################
// USAGE STATISTICS, AS THEY TRAVEL (owner decision, 2026-12-11: the desktop CRT's launch
// check-in and board views, "option 2" - a switch in Settings, on at first, as Apple's App Store
// Review Guideline 5.1.1(ii) asks a way to say no). The desktop CRT's CRT.Data/CheckInContract,
// BoardViewContract and the BoardViewRules this app applies, copied here, as this app shares no
// code with it. When the desktop's contracts change, this changes with it.
//
//   The check-in - a URL-encoded form posted at most once a day: at the start, and again when the
//   day changes while the app runs (UsageReporter.CheckInAsync) -
//   "control" saying "CRT", the operating system, its version and the CPU, and the day number
//   (DayNumberField). The app's version is not in the form: it is the request's User-Agent
//   ("CRT iPhone 1.0.0-alpha.1", "CRT iPad 1.1.0"), which the server reads as the version - it must hold "CRT " and
//   only letters, digits and  ,.#()*[]!:/-  (its CheckInRules).
//
//   Board views - JSON reports, each a batch of views: a board on screen for
//   MinimumTimeOnScreen. A report is sent again UNCHANGED, with the same BatchId, until an answer
//   finishes it (DeliveryFor), so the server can tell a retry from a new report and never counts
//   a view twice.
//
// *** THE SERVER KEEPS NO ADDRESS (the desktop's server 23.2.0, 2026-12-12: "How can we remove the
// IP address from the 'ping home' feature"; the live server from its patch 12.1.2 - the 12.1.0
// before it stores a check-in's address, and asks ip-api.com about a check-in's and a board view
// report's). *** For a check-in and for a board view it keeps the country alone, looked up in
// DB-IP's list on the server itself (ip-api.com before), and the address is forgotten; nor is the
// day number kept. It keeps a check-in with the time it came, a view with its ViewedUtc, and each
// report's BatchId, apart from the views, for 60 days. About's Privacy text says so, and changes
// with any of it.
// ###########################################################################################
public static class UsageContract
{
    // Under the server's "/api/": CRT.App's AppConfig.CrtServerBaseUrl.
    public static readonly Uri LiveServer = new("https://classic-repair-toolbox.dk/api/");

    public const string CheckInPath = "usage/check-in";
    public const string BoardViewsPath = "usage/board-views";

    // CheckInContract's field names, and what "control" must say.
    public const string ControlField = "control";
    public const string OsHighlevelField = "osHighlevel";
    public const string OsVersionField = "osVersion";
    public const string CpuField = "cpu";
    public const string ControlValue = "CRT";

    // ###########################################################################################
    // *** THE DAY NUMBER (the desktop's CheckInContract.DayNumberField, owner request, 2026-12-12).
    // *** A random number made new each day and sent with the check-in: the server stores no
    // address, and told senders apart only by their internet connection and the setup they say
    // they are - and two iPhones on one iOS version say the same, so two phones at home counted as
    // one. With it each counts once that day. It says nothing of who sent it, the server never
    // stores it, and as it is new every day it links no day to the next. Kept on the phone only
    // until the server answers (PhoneSettings.CheckInDayNumberFor, NoteCheckedIn).
    // ###########################################################################################
    public const string DayNumberField = "dayNumber";

    // A day number is this many lower-case hexadecimal digits - 128 random bits.
    public const int DayNumberLength = 32;

    // BoardViewRules: how long a board must be on screen to count, how many views one report may
    // carry, how old a view may be (and how far ahead of the clock) and still count, and the most
    // views kept waiting - past it the oldest go.
    public static readonly TimeSpan MinimumTimeOnScreen = TimeSpan.FromSeconds(10);
    public const int MaxViewsPerReport = 200;
    public static readonly TimeSpan MaxAge = TimeSpan.FromDays(30);
    public static readonly TimeSpan MaxAhead = TimeSpan.FromDays(1);
    public const int MaxWaitingViews = 5000;

    public static bool IsCountable(DateTimeOffset viewedUtc, DateTimeOffset now) =>
        viewedUtc >= now - UsageContract.MaxAge && viewedUtc <= now + UsageContract.MaxAhead;

    // BoardViewContract.DeliveryFor: what to do with a report after the server answered `status`
    // (0 = no answer at all). Accepted is done, and so is a refusal of the report itself (400,
    // 413, 415, 422): sent again it would be refused again, and every view behind it would wait.
    // The check-in is done for the day by the same rule (UsageReporter.CheckInAsync).
    // Everything else - no answer, 429, a server fault, any other 4xx (a server without the route,
    // a proxy set up wrong) - keeps it, to be sent again.
    public static bool IsDone(int status) =>
        status is (>= 200 and < 300) or 400 or 413 or 415 or 422;

    // The form the check-in posts - the day number last, and only when there is one.
    public static FormUrlEncodedContent CheckInForm(UsageMachine machine, string? dayNumber = null)
    {
        List<KeyValuePair<string, string>> fields =
        [
            new(UsageContract.ControlField, UsageContract.ControlValue),
            new(UsageContract.OsHighlevelField, machine.OsHighlevel),
            new(UsageContract.OsVersionField, machine.OsVersion),
            new(UsageContract.CpuField, machine.Cpu),
        ];

        if (!string.IsNullOrEmpty(dayNumber))
            fields.Add(new(UsageContract.DayNumberField, dayNumber));

        return new FormUrlEncodedContent(fields);
    }

    // A new day number - see DayNumberField.
    public static string NewDayNumber() =>
        Convert.ToHexStringLower(RandomNumberGenerator.GetBytes(UsageContract.DayNumberLength / 2));

    // Whether `value` is a day number as NewDayNumber makes one.
    public static bool IsDayNumber(string? value) =>
        value is { Length: UsageContract.DayNumberLength } && value.All(digit => digit is (>= '0' and <= '9') or (>= 'a' and <= 'f'));

    // ###########################################################################################
    // *** THE DAY A CHECK-IN COUNTS FOR: THE SERVER'S OWN DAY (the desktop's CheckInContract.DayOf).
    // *** The phone checks in at most once a day, and the server counts a sender once a day - on
    // ITS local day, Danish time (CET, and CEST from the last Sunday of March to the last Sunday of
    // October, each change at 01:00 UTC). Worked out here by that rule, not by the phone's time
    // zones: counted by the phone's own day, a check-in either side of a midnight in Denmark was one
    // day to the phone and two to the server, or the other way round. "2026-12-12".
    // ###########################################################################################
    public static string DayOf(DateTimeOffset moment)
    {
        DateTime utc = moment.UtcDateTime;
        bool isSummerTime = utc >= UsageContract.LastSundayAtOneUtc(utc.Year, 3) && utc < UsageContract.LastSundayAtOneUtc(utc.Year, 10);

        return utc.AddHours(isSummerTime ? 2 : 1).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }

    // 01:00 UTC on the last Sunday of a month - when the EU's summer time starts (March) and ends (October).
    private static DateTime LastSundayAtOneUtc(int year, int month)
    {
        var lastDay = new DateTime(year, month, DateTime.DaysInMonth(year, month), 1, 0, 0, DateTimeKind.Utc);

        return lastDay.AddDays(-(int)lastDay.DayOfWeek);
    }

    // The body a report is sent as - as the server reads it (ReviewApiContract.WireSettings:
    // camelCase, nulls left out).
    public static string ToJson(BoardViewReport report) => JsonSerializer.Serialize(report, UsageJson.Default.BoardViewReport);
}

// ###########################################################################################
// The phone a report comes from, as the check-in and every report describe it - the desktop
// CRT's OnlineServices.DescribeMachine, with iOS and Android named, and the CPU in its words.
// Version is "CRT iPhone 1.0.0-alpha.1", or "CRT iPad 1.1.0" on an iPad (from version 1.1.0, which
// runs on the iPad too): the desktop's is "CRT 2026.10.0", so the three are told apart on the
// server, which keeps the version as it is sent.
// ###########################################################################################
public sealed record UsageMachine(string Version, string OsHighlevel, string OsVersion, string Cpu)
{
    public static UsageMachine Of(string appVersion)
    {
        string os = OperatingSystem.IsIOS() ? "iOS"
            : OperatingSystem.IsAndroid() ? "Android"
            : OperatingSystem.IsMacOS() ? "macOS"
            : OperatingSystem.IsWindows() ? "Windows"
            : OperatingSystem.IsLinux() ? "Linux"
            : "Unknown";

        string phone = OperatingSystem.IsIOS() ? UsageMachine.AppleKind(ThisDevice.ModelCode) : OperatingSystem.IsAndroid() ? "Android" : "phone preview";

        string cpu = RuntimeInformation.ProcessArchitecture switch
        {
            Architecture.X64 => "64-bit",
            Architecture.X86 => "32-bit",
            Architecture.Arm64 => "ARM 64-bit",
            Architecture.Arm => "ARM 32-bit",
            var other => other.ToString(),
        };

        // As the desktop's: "iOS 27.2.0" on an iPhone (seen in the simulator, 2026-12-11).
        return new UsageMachine($"CRT {phone} {appVersion}", os, RuntimeInformation.OSDescription, cpu);
    }

    // "iPad" for an iPad's model code ("iPad14,9", or iOS's own "iPad" where uname gave none -
    // IosDevice), "iPhone" for any other: the app ran on the iPhone alone up to 1.0.0.
    internal static string AppleKind(string? modelCode) =>
        modelCode?.StartsWith("iPad", StringComparison.Ordinal) == true ? "iPad" : "iPhone";
}

// One report: a batch of views from one phone. BatchId is new for each batch, never for a phone.
// Setters, never init: the compiled JSON reader sets a missing init-only property to null.
public sealed class BoardViewReport
{
    public string BatchId { get; set; } = string.Empty;
    public string Version { get; set; } = string.Empty;
    public string? OsHighlevel { get; set; }
    public string? OsVersion { get; set; }
    public string? Cpu { get; set; }
    public List<BoardView>? Views { get; set; } = [];
}

// One view: the board ("Commodore/C64/250407"), when it had been on screen long enough to count,
// and whether it came from the desktop CRT's beta data - never, on the phone.
public sealed class BoardView
{
    public string? BoardId { get; set; }
    public DateTimeOffset ViewedUtc { get; set; }
    public bool FromBeta { get; set; }
}

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(BoardViewReport))]
[JsonSerializable(typeof(BoardViewOutbox))]
internal sealed partial class UsageJson : JsonSerializerContext;
