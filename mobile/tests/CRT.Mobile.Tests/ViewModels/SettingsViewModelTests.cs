using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class SettingsViewModelTests : IDisposable
{
    private readonly TempFolder folder = new();
    private readonly RecordingNavigator navigator = new();
    private readonly FakeServer server = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.folder.Dispose();
    }

    private string File => Path.Combine(this.folder.Path, "settings.json");

    private string CacheFolder => Path.Combine(this.folder.Path, "cache");

    private DataClient Data => this.server.ClientCachingIn(this.CacheFolder);

    // Owner request, 2026-12-13: "show the data amount somewhere in Settings" - everything in the
    // cache, its board files and ETags too, counted as the page opens, in the desktop's wording.
    [Fact]
    public async Task The_data_on_the_phone_is_counted_as_the_page_opens()
    {
        Directory.CreateDirectory(Path.Combine(this.CacheFolder, "Files", "ab"));
        await System.IO.File.WriteAllBytesAsync(Path.Combine(this.CacheFolder, "main.json"), new byte[1024], TestContext.Current.CancellationToken);
        await System.IO.File.WriteAllBytesAsync(Path.Combine(this.CacheFolder, "Files", "ab", "x.png"), new byte[1536 * 1024], TestContext.Current.CancellationToken);
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);
        Assert.Null(page.SavedData);

        await page.CountSavedDataAsync();

        Assert.Equal("1.5 MB", page.SavedData);
    }

    [Fact]
    public async Task A_phone_with_no_data_yet_says_so_in_bytes()
    {
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);

        await page.CountSavedDataAsync();

        Assert.Equal("0 bytes", page.SavedData);
    }

    // Owner requests, 2026-12-14: "a possibility to clear all downloaded data", asked first "as a
    // popup" - saying what it deletes - then deleted and counted again.
    [Fact]
    public async Task Delete_downloaded_data_asks_first_then_deletes_it_all_and_counts_again()
    {
        await this.SaveSomeData();
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);
        await page.CountSavedDataAsync();
        Assert.True(page.DeleteDataCommand.CanExecute(null));
        var shown = new List<string?>();
        page.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(SettingsViewModel.SavedData))
                shown.Add(page.SavedData);
        };

        await page.DeleteDataCommand.ExecuteAsync(null);

        Assert.Equal(
            [("Delete downloaded data?", "This deletes 1.5 MB from this device. What you open next downloads again.", "Delete")],
            this.navigator.Questions);
        Assert.Empty(Directory.EnumerateFiles(this.CacheFolder, "*", SearchOption.AllDirectories));

        // "Deleting…" while it runs, then what is left.
        Assert.Equal([SettingsViewModel.Deleting, "0 bytes"], shown);
        Assert.False(page.DeleteDataCommand.CanExecute(null));
    }

    [Fact]
    public async Task Delete_downloaded_data_cancelled_keeps_it()
    {
        await this.SaveSomeData();
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);
        await page.CountSavedDataAsync();
        this.navigator.Answer = false;

        await page.DeleteDataCommand.ExecuteAsync(null);

        Assert.Single(this.navigator.Questions);
        Assert.Equal(2, Directory.EnumerateFiles(this.CacheFolder, "*", SearchOption.AllDirectories).Count());
        Assert.Equal("1.5 MB", page.SavedData);
        Assert.True(page.DeleteDataCommand.CanExecute(null));
    }

    // Nothing to ask about before the count is in, nor with nothing on the phone.
    [Fact]
    public async Task Delete_downloaded_data_waits_for_the_count_and_for_something_to_delete()
    {
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);
        Assert.False(page.DeleteDataCommand.CanExecute(null));

        await page.CountSavedDataAsync();

        Assert.False(page.DeleteDataCommand.CanExecute(null));
    }

    // The page the text under the switch names - a link in that text, as in the desktop's.
    [Fact]
    public async Task Fun_facts_under_usage_statistics_opens_the_fun_facts_page()
    {
        var page = new SettingsViewModel(this.navigator, new PhoneSettings(), this.Data);

        await page.FunFacts.OpenCommand.ExecuteAsync(null);

        Assert.Equal([new Uri("https://classic-repair-toolbox.dk/funfacts/")], this.navigator.Links);
    }

    private async Task SaveSomeData()
    {
        Directory.CreateDirectory(Path.Combine(this.CacheFolder, "Files", "ab"));
        await System.IO.File.WriteAllBytesAsync(Path.Combine(this.CacheFolder, "main.json"), new byte[1024], TestContext.Current.CancellationToken);
        await System.IO.File.WriteAllBytesAsync(Path.Combine(this.CacheFolder, "Files", "ab", "x.png"), new byte[1535 * 1024], TestContext.Current.CancellationToken);
    }

    // Off at first; switched on, saved - the data client reads it as each board is opened.
    [Fact]
    public void Updates_over_wifi_only_start_off_and_switched_on_are_saved()
    {
        var page = new SettingsViewModel(this.navigator, PhoneSettings.Load(this.File), this.Data);
        Assert.False(page.UpdatesOnWifiOnly);

        page.UpdatesOnWifiOnly = true;

        Assert.True(PhoneSettings.Load(this.File).UpdatesOnWifiOnly);
        Assert.Equal(1, this.navigator.SettingsApplied);
    }

    [Fact]
    public void A_theme_chosen_is_put_on_at_once_marked_and_saved()
    {
        var page = new SettingsViewModel(this.navigator, PhoneSettings.Load(this.File), this.Data);
        Assert.Equal(["System", "Light", "Dark"], page.Themes.Select(t => t.Name));
        Assert.Equal(["System"], page.Themes.Where(t => t.IsChosen).Select(t => t.Name));

        page.Themes.Single(t => t.Name == "Dark").ChooseCommand.Execute(null);
        page.Themes.Single(t => t.Name == "Dark").ChooseCommand.Execute(null);

        Assert.Equal(1, this.navigator.SettingsApplied);
        Assert.Equal(["Dark"], page.Themes.Where(t => t.IsChosen).Select(t => t.Name));
        Assert.Equal(AppTheme.Dark, PhoneSettings.Load(this.File).Theme);
    }

    // On at first; turned off, saved and put on the app - which deletes what still waits to be
    // sent (MainViewTests).
    [Fact]
    public void Usage_statistics_start_on_and_switched_off_are_saved_and_put_on()
    {
        var page = new SettingsViewModel(this.navigator, PhoneSettings.Load(this.File), this.Data);
        Assert.True(page.SendUsage);

        page.SendUsage = false;
        page.SendUsage = false;

        Assert.Equal(1, this.navigator.SettingsApplied);
        Assert.False(PhoneSettings.Load(this.File).SendUsage);
    }

    [Fact]
    public void The_click_and_the_vibration_are_saved_and_put_on_when_switched()
    {
        var page = new SettingsViewModel(this.navigator, PhoneSettings.Load(this.File), this.Data);
        var changed = new List<string?>();
        page.PropertyChanged += (_, e) => changed.Add(e.PropertyName);

        page.TapSound = true;
        page.TapVibration = true;
        page.TapVibration = false;
        page.TapVibration = false;

        PhoneSettings saved = PhoneSettings.Load(this.File);
        Assert.True(saved.TapSound);
        Assert.False(saved.TapVibration);
        Assert.Equal(["TapSound", "TapVibration", "TapVibration"], changed);
        Assert.Equal(3, this.navigator.SettingsApplied);
    }
}
