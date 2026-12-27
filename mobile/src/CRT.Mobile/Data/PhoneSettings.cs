using System.Text.Json;
using System.Text.Json.Serialization;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Data;

// ###########################################################################################
// WHAT THE PHONE REMEMBERS OF HOW IT WAS LEFT: how tall the component panel was dragged, the
// region (PAL or NTSC) last chosen on each board (owner request, 2026-12-11) - a board never set
// starts in the one last chosen on any - what the Settings page chooses: the theme, whether a
// tap clicks or vibrates, whether data updates wait for Wi-Fi, and whether usage statistics are
// sent - whether the screen stays on while a schematic is open, the email address feedback
// was last sent with, and the day of the last check-in (with that day's number until the server
// answers it). One small file in the app's own folder - not the cache, which the phone may empty.
//
// A file that is missing, cut short or from a later version gives the defaults; one that cannot
// be written leaves the choice for this run only. Neither is worth an error.
// ###########################################################################################
public sealed class PhoneSettings
{
    private readonly string? path;

    // The region last chosen on each board, by its id ("Commodore/C64/250407").
    private readonly Dictionary<string, string> boardRegions = new(StringComparer.Ordinal);

    // Kept in memory only - for tests, and for a phone with nowhere to write.
    public PhoneSettings()
    {
    }

    private PhoneSettings(string path, SettingsFile saved)
    {
        this.path = path;
        this.SheetShare = SheetSize.Clamp(saved.SheetShare ?? SheetSize.Default);
        this.Region = saved.Region?.Trim() is { Length: > 0 } region ? region : ComponentContent.Pal;

        foreach ((string board, string? boardRegion) in saved.BoardRegions ?? [])
        {
            if (board.Length > 0 && boardRegion?.Trim() is { Length: > 0 } chosen)
                this.boardRegions[board] = chosen;
        }

        this.Theme = AppTheme.Normalize(saved.Theme);
        this.TapSound = saved.TapSound ?? false;
        this.TapVibration = saved.TapVibration ?? false;
        this.UpdatesOnWifiOnly = saved.UpdatesOnWifiOnly ?? false;
        this.KeepScreenOn = saved.KeepScreenOn ?? false;
        this.FeedbackEmail = saved.FeedbackEmail?.Trim() ?? string.Empty;
        this.SendUsage = saved.SendUsage ?? true;
        this.LastCheckInDay = saved.LastCheckInDay;

        if (this.SendUsage)
        {
            this.checkInDayNumber = saved.CheckInDayNumber;
            this.checkInDayNumberDay = saved.CheckInDayNumberDay;
        }
    }

    // How much of the schematic page the component panel takes, 0-1 (SheetSize).
    public double SheetShare { get; set; } = SheetSize.Default;

    // The region last chosen on any board.
    public string Region { get; private set; } = ComponentContent.Pal;

    // The board's region, as last chosen on it - else as last chosen anywhere.
    public string RegionFor(string boardId) =>
        this.boardRegions.TryGetValue(boardId, out string? region) ? region : this.Region;

    public void KeepRegion(string boardId, string region)
    {
        if (boardId.Length > 0)
            this.boardRegions[boardId] = region;

        this.Region = region;
    }

    // AppTheme.System, Light or Dark.
    public string Theme { get; set; } = AppTheme.System;

    // A click, and a light vibration, when a button or the schematic is tapped (Logic/TapFeedback).
    // Both off at first: an iPhone app is quiet unless asked otherwise.
    public bool TapSound { get; set; }

    public bool TapVibration { get; set; }

    // On mobile data, a board already on the phone is shown as saved, without asking for a newer
    // version (DataClient.UpdatesWait; owner request, 2026-12-13). Off at first: the updates are
    // small, and a board's own data is what a repair should see.
    public bool UpdatesOnWifiOnly { get; set; }

    // The screen kept on while a schematic is open, and what is opened from it - the toggle over
    // the schematic (owner request, 2026-12-15; MainView.KeepsScreenOn). Off at first: the
    // phone's own Auto-Lock is what someone chose.
    public bool KeepScreenOn { get; set; }

    // The address feedback was last sent with (FeedbackViewModel) - empty when none was given.
    public string FeedbackEmail { get; set; } = string.Empty;

    // Feedback written and not sent when its page was left - by the back arrow, a tap on the bar
    // beside it or the swipe from the edge - written in again when the page is opened again.
    // Kept while the app runs only, never in the file: what someone wrote but did not send is not
    // stored on the phone.
    public (string Email, string Text)? FeedbackDraft { get; set; }

    // Whether usage statistics are sent (UsageReporter): on until turned off in Settings (owner
    // decision, 2026-12-11). Turned off, the day number goes too: nothing is sent to need it.
    public bool SendUsage
    {
        get;
        set
        {
            field = value;

            if (!value)
                (this.checkInDayNumber, this.checkInDayNumberDay) = (null, null);
        }
    } = true;

    // The day of the last check-in the server ANSWERED, as the server counts it ("2026-12-12",
    // UsageContract.DayOf), or null - the phone checks in at most once a day, as the desktop CRT
    // (owner decision, 2026-12-12: the server stores no address, so a check-in a day stands for an
    // installation in use that day). Kept only as an answer comes, so a start with no connection
    // tries again at the next.
    public string? LastCheckInDay { get; private set; }

    // The day number the check-in sends on checkInDayNumberDay - see CheckInDayNumberFor.
    private string? checkInDayNumber;
    private string? checkInDayNumberDay;

    // ###########################################################################################
    // The day number the check-in sends on `day` (the desktop's UserSettings.CheckInDayNumberForAsync):
    // the one kept for that day, else a new one - so a check-in sent again the same day, its answer
    // lost, sends the same number and the server counts it once. The next day makes a new one, so
    // nothing links the days.
    //
    // *** A NEW NUMBER IS IN THE FILE BEFORE IT IS HANDED OUT, OR NONE IS. *** A number not kept is a
    // new one at every start, and the server counts each as another phone; with none it counts the
    // check-in by connection and setup, as it does an older CRT's. So null when there is no file
    // (the tests' settings) or it cannot be written.
    // ###########################################################################################
    public string? CheckInDayNumberFor(string day)
    {
        if (string.Equals(this.checkInDayNumberDay, day, StringComparison.Ordinal) && UsageContract.IsDayNumber(this.checkInDayNumber))
            return this.checkInDayNumber;

        if (this.path is null)
            return null;

        string number = UsageContract.NewDayNumber();
        (this.checkInDayNumber, this.checkInDayNumberDay) = (number, day);

        if (this.Write())
            return number;

        (this.checkInDayNumber, this.checkInDayNumberDay) = (null, null);
        return null;
    }

    // The server answered the check-in of `day`: no other is sent that day, and the day number is let
    // go of - it was kept only to be sent again unanswered.
    public void NoteCheckedIn(string day)
    {
        this.LastCheckInDay = day;
        (this.checkInDayNumber, this.checkInDayNumberDay) = (null, null);
        this.Save();
    }

    // ###########################################################################################
    // A missing file gives the defaults. *** ONE THERE BUT NOT READ KEEPS USAGE STATISTICS OFF
    // (code review, 2026-12-12). *** Read as defaults, an unreadable file turned statistics back on
    // for someone who had turned them off - and the first check-in, at the start, wrote the defaults
    // over their file. So statistics are off that run, unless the file still plainly says they are
    // on; off, nothing is sent, and nothing writes the file until a setting is changed.
    // ###########################################################################################
    public static PhoneSettings Load(string path)
    {
        SettingsFile saved;
        byte[]? bytes = null;

        try
        {
            if (File.Exists(path))
            {
                bytes = File.ReadAllBytes(path);
                saved = JsonSerializer.Deserialize(bytes, SettingsJson.Default.SettingsFile) ?? throw new JsonException("The settings are null.");
            }
            else
            {
                saved = new SettingsFile();
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException)
        {
            saved = new SettingsFile { SendUsage = PhoneSettings.SendUsageIn(bytes) ?? false };
        }

        return new PhoneSettings(path, saved);
    }

    // What a file that will not read says of "sendUsage", if it plainly says it.
    private static bool? SendUsageIn(byte[]? json)
    {
        if (json is null)
            return null;

        try
        {
            var reader = new Utf8JsonReader(json);

            if (!reader.Read() || reader.TokenType != JsonTokenType.StartObject)
                return null;

            while (reader.Read() && reader.TokenType == JsonTokenType.PropertyName)
            {
                bool isSendUsage = reader.ValueTextEquals("sendUsage");

                if (!reader.Read())
                    return null;

                if (isSendUsage)
                    return reader.TokenType switch { JsonTokenType.True => true, JsonTokenType.False => false, _ => null };

                reader.Skip();
            }
        }
        catch (JsonException)
        {
            // Broken before it was reached.
        }

        return null;
    }

    public void Save() => this.Write();

    // False when there is no file, or it could not be written.
    private bool Write()
    {
        if (this.path is null)
            return false;

        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(this.path)!);
            string part = this.path + ".part";
            var saved = new SettingsFile
            {
                SheetShare = this.SheetShare,
                Region = this.Region,
                BoardRegions = this.boardRegions.ToDictionary(pair => pair.Key, pair => (string?)pair.Value, StringComparer.Ordinal),
                Theme = this.Theme,
                TapSound = this.TapSound,
                TapVibration = this.TapVibration,
                UpdatesOnWifiOnly = this.UpdatesOnWifiOnly,
                KeepScreenOn = this.KeepScreenOn,
                FeedbackEmail = this.FeedbackEmail,
                SendUsage = this.SendUsage,
                LastCheckInDay = this.LastCheckInDay,
                CheckInDayNumber = this.checkInDayNumber,
                CheckInDayNumberDay = this.checkInDayNumberDay,
            };
            File.WriteAllBytes(part, JsonSerializer.SerializeToUtf8Bytes(saved, SettingsJson.Default.SettingsFile));
            File.Move(part, this.path, overwrite: true);
            return true;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Remembered until the app closes, then forgotten.
            return false;
        }
    }
}

internal sealed class SettingsFile
{
    [JsonPropertyName("sheetShare")] public double? SheetShare { get; set; }
    [JsonPropertyName("region")] public string? Region { get; set; }
    [JsonPropertyName("boardRegions")] public Dictionary<string, string?>? BoardRegions { get; set; }
    [JsonPropertyName("theme")] public string? Theme { get; set; }
    [JsonPropertyName("tapSound")] public bool? TapSound { get; set; }
    [JsonPropertyName("tapVibration")] public bool? TapVibration { get; set; }
    [JsonPropertyName("updatesOnWifiOnly")] public bool? UpdatesOnWifiOnly { get; set; }
    [JsonPropertyName("keepScreenOn")] public bool? KeepScreenOn { get; set; }
    [JsonPropertyName("feedbackEmail")] public string? FeedbackEmail { get; set; }
    [JsonPropertyName("sendUsage")] public bool? SendUsage { get; set; }

    // Left out when empty, as the desktop's: a day number let go of leaves no trace in the file.
    [JsonPropertyName("lastCheckInDay")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? LastCheckInDay { get; set; }

    [JsonPropertyName("checkInDayNumber")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? CheckInDayNumber { get; set; }

    [JsonPropertyName("checkInDayNumberDay")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? CheckInDayNumberDay { get; set; }
}

[JsonSerializable(typeof(SettingsFile))]
internal sealed partial class SettingsJson : JsonSerializerContext;
