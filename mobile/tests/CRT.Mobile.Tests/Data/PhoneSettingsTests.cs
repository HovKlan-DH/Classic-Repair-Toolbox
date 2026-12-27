using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Data;

public sealed class PhoneSettingsTests : IDisposable
{
    private readonly TempFolder folder = new();

    public void Dispose() => this.folder.Dispose();

    private string File => Path.Combine(this.folder.Path, "CRT-Mobile", "settings.json");

    [Fact]
    public void A_first_start_has_the_defaults_and_what_is_saved_is_there_next_time()
    {
        PhoneSettings first = PhoneSettings.Load(this.File);
        Assert.Equal(SheetSize.Default, first.SheetShare);
        Assert.Equal("PAL", first.Region);

        first.SheetShare = 0.65;
        first.KeepRegion("Commodore/C64/250407", "NTSC");
        first.KeepRegion("Commodore/C64/250469", "PAL");
        first.Save();

        PhoneSettings next = PhoneSettings.Load(this.File);
        Assert.Equal(0.65, next.SheetShare);
        Assert.Equal("NTSC", next.RegionFor("Commodore/C64/250407"));
        Assert.Equal("PAL", next.RegionFor("Commodore/C64/250469"));
        Assert.Equal("PAL", next.RegionFor("Commodore/C128/310378"));
    }

    [Fact]
    public void The_settings_pages_choices_start_quiet_in_the_phones_theme_and_are_there_next_time()
    {
        PhoneSettings first = PhoneSettings.Load(this.File);
        Assert.Equal(AppTheme.System, first.Theme);
        Assert.False(first.TapSound);
        Assert.False(first.TapVibration);
        Assert.False(first.UpdatesOnWifiOnly);
        Assert.False(first.KeepScreenOn);
        Assert.True(first.SendUsage);   // on until turned off (owner decision, 2026-12-11)

        first.Theme = AppTheme.Dark;
        first.TapSound = true;
        first.TapVibration = true;
        first.UpdatesOnWifiOnly = true;
        first.KeepScreenOn = true;
        first.SendUsage = false;
        first.Save();

        PhoneSettings next = PhoneSettings.Load(this.File);
        Assert.Equal(AppTheme.Dark, next.Theme);
        Assert.True(next.TapSound);
        Assert.True(next.TapVibration);
        Assert.True(next.UpdatesOnWifiOnly);
        Assert.True(next.KeepScreenOn);
        Assert.False(next.SendUsage);
    }

    // A file from before the Settings page, and one naming a theme this app does not know.
    [Theory]
    [InlineData("{\"sheetShare\":0.5,\"region\":\"NTSC\"}")]
    [InlineData("{\"theme\":\"Sepia\"}")]
    public void A_theme_missing_or_unknown_is_the_phones(string content)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(this.File)!);
        System.IO.File.WriteAllText(this.File, content);

        Assert.Equal(AppTheme.System, PhoneSettings.Load(this.File).Theme);
    }

    [Theory]
    [InlineData("not json at all")]
    [InlineData("{\"sheetShare\":\"tall\"}")]
    [InlineData("")]
    public void A_file_that_cannot_be_read_gives_the_defaults(string content)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(this.File)!);
        System.IO.File.WriteAllText(this.File, content);

        PhoneSettings settings = PhoneSettings.Load(this.File);

        Assert.Equal(SheetSize.Default, settings.SheetShare);
        Assert.Equal("PAL", settings.Region);
    }

    // A file there but not read keeps usage statistics off that run - read as the defaults, it
    // turned them back on for someone who had turned them off - unless it plainly says they are on.
    [Theory]
    [InlineData("{\"sendUsage\":false,\"sheetShare\":\"tall\"}", false)]
    [InlineData("{\"sheetShare\":\"tall\",\"sendUsage\":true}", true)]
    [InlineData("{\"boardRegions\":{\"Commodore/C64/250407\":\"NTSC\"},\"sendUsage\":true,\"sheetShare\":\"tall\"}", true)]
    [InlineData("{\"sheetShare\":\"tall\"}", false)]
    [InlineData("not json at all", false)]
    [InlineData("null", false)]
    [InlineData("", false)]
    public void A_file_that_cannot_be_read_keeps_usage_statistics_off_unless_it_says_on(string content, bool sendUsage)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(this.File)!);
        System.IO.File.WriteAllText(this.File, content);

        Assert.Equal(sendUsage, PhoneSettings.Load(this.File).SendUsage);
    }

    [Fact]
    public void A_size_out_of_bounds_is_brought_within_them()
    {
        Directory.CreateDirectory(Path.GetDirectoryName(this.File)!);
        System.IO.File.WriteAllText(this.File, "{\"sheetShare\":5,\"region\":\" \"}");

        PhoneSettings settings = PhoneSettings.Load(this.File);

        Assert.Equal(SheetSize.Largest, settings.SheetShare);
        Assert.Equal("PAL", settings.Region);
    }

    // The check-in's day number (the desktop's UserSettings.CheckInDayNumberForAsync): the same all
    // day, across starts, until the server answers - then gone, and the day kept.
    [Fact]
    public void The_days_number_is_kept_across_starts_until_the_check_in_is_answered()
    {
        string number = PhoneSettings.Load(this.File).CheckInDayNumberFor("2026-12-12")!;

        Assert.True(UsageContract.IsDayNumber(number));
        Assert.Equal(number, PhoneSettings.Load(this.File).CheckInDayNumberFor("2026-12-12"));
        Assert.NotEqual(number, PhoneSettings.Load(this.File).CheckInDayNumberFor("2026-12-13"));

        PhoneSettings settings = PhoneSettings.Load(this.File);
        settings.NoteCheckedIn("2026-12-13");

        PhoneSettings next = PhoneSettings.Load(this.File);
        Assert.Equal("2026-12-13", next.LastCheckInDay);
        Assert.DoesNotContain("checkInDayNumber", System.IO.File.ReadAllText(this.File), StringComparison.Ordinal);
    }

    // Usage statistics turned off: nothing is sent, so the number has nothing left to do.
    [Fact]
    public void Usage_statistics_turned_off_forget_the_days_number()
    {
        PhoneSettings settings = PhoneSettings.Load(this.File);
        string number = settings.CheckInDayNumberFor("2026-12-12")!;

        settings.SendUsage = false;
        settings.Save();

        Assert.DoesNotContain(number, System.IO.File.ReadAllText(this.File), StringComparison.Ordinal);
        Assert.DoesNotContain("checkInDayNumber", System.IO.File.ReadAllText(this.File), StringComparison.Ordinal);
    }

    // A number not kept would be a new one at every start - another phone each time to the server -
    // so none is handed out when it cannot be kept: no file, or one that cannot be written.
    [Fact]
    public void No_days_number_is_handed_out_that_cannot_be_kept()
    {
        string blocked = Path.Combine(this.folder.Path, "a file");
        System.IO.File.WriteAllText(blocked, "in the way");

        Assert.Null(PhoneSettings.Load(Path.Combine(blocked, "settings.json")).CheckInDayNumberFor("2026-12-12"));
        Assert.Null(new PhoneSettings().CheckInDayNumberFor("2026-12-12"));
    }

    [Fact]
    public void Nowhere_to_save_keeps_the_choice_for_this_run_without_an_error()
    {
        string blocked = Path.Combine(this.folder.Path, "a file");
        System.IO.File.WriteAllText(blocked, "in the way");
        PhoneSettings settings = PhoneSettings.Load(Path.Combine(blocked, "settings.json"));

        settings.KeepRegion("Commodore/C64/250407", "NTSC");
        settings.Save();

        Assert.Equal("NTSC", settings.RegionFor("Commodore/C64/250407"));
    }
}
