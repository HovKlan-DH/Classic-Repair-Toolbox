using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// THE SETTINGS PAGE (owner request, 2026-12-11: "an "About" somewhere and a "Settings", so the
// user can decide if he wants e.g. the sound when clicking something"), opened from its row
// on the first page: the theme, a click and a vibration on every tap, whether data updates wait
// for Wi-Fi, how much data the phone holds and a way to delete it all, and whether usage
// statistics are sent. Each choice is saved, and takes effect, the moment it is made. About and
// the feedback are rows of the first page beside it (owner request, 2026-12-15).
// ###########################################################################################
public sealed partial class SettingsViewModel : PageViewModel
{
    private readonly INavigator navigator;
    private readonly PhoneSettings settings;
    private readonly DataClient data;

    public SettingsViewModel(INavigator navigator, PhoneSettings settings, DataClient data)
    {
        this.navigator = navigator;
        this.settings = settings;
        this.data = data;
        this.Themes = AppTheme.All.Select(theme => new Choice(theme, this.ChooseTheme)).ToList();
        this.FunFacts = new LinkItem("Fun facts", "https://classic-repair-toolbox.dk/funfacts/", navigator);
        this.MarkChosenTheme();
    }

    public override string Title => "Settings";

    public IReadOnlyList<Choice> Themes { get; }

    public bool TapSound
    {
        get => this.settings.TapSound;
        set
        {
            if (this.SetProperty(this.settings.TapSound, value, this.settings, (settings, on) => settings.TapSound = on))
                this.Keep();
        }
    }

    public bool TapVibration
    {
        get => this.settings.TapVibration;
        set
        {
            if (this.SetProperty(this.settings.TapVibration, value, this.settings, (settings, on) => settings.TapVibration = on))
                this.Keep();
        }
    }

    // How much of the data the phone holds ("145.3 MB", FileSizeWording) - null until counted, as
    // the page opens (owner request, 2026-12-13: "show the data amount somewhere in Settings").
    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(DeleteDataCommand))]
    public partial string? SavedData { get; private set; }

    private long savedBytes;

    internal const string Deleting = "Deleting…";

    // On mobile data, boards already on the phone are shown as saved (DataClient.UpdatesWait).
    public bool UpdatesOnWifiOnly
    {
        get => this.settings.UpdatesOnWifiOnly;
        set
        {
            if (this.SetProperty(this.settings.UpdatesOnWifiOnly, value, this.settings, (settings, on) => settings.UpdatesOnWifiOnly = on))
                this.Keep();
        }
    }

    // The page the statistics make, which the text under the switch names - a link in that text,
    // as in the desktop's (its AppConfig.FunFactsPageUrl; SettingsPage.axaml.cs).
    public LinkItem FunFacts { get; }

    // Usage statistics (UsageReporter) - on at first; turned off, what still waits to be sent is
    // deleted (MainView.ApplySettings).
    public bool SendUsage
    {
        get => this.settings.SendUsage;
        set
        {
            if (this.SetProperty(this.settings.SendUsage, value, this.settings, (settings, on) => settings.SendUsage = on))
                this.Keep();
        }
    }

    // The data counted beside the page's load, not as it: the loading strip would flash over the
    // settings for the moment counting takes. The task ends with the count (the tests wait for it).
    protected override Task LoadCoreAsync()
    {
        _ = this.CountSavedDataAsync();
        return Task.CompletedTask;
    }

    internal async Task CountSavedDataAsync()
    {
        this.savedBytes = await Task.Run(this.data.SavedBytes);
        this.SavedData = FileSizeWording.Format(this.savedBytes);
    }

    // "Delete downloaded data" (owner requests, 2026-12-14: "a possibility to clear all downloaded
    // data", asking first "as a popup") - as an iPhone asks before deleting what cannot be had back
    // without a connection. Nothing to delete until counted, nor with nothing on the phone; and
    // not again while asking or deleting. Counted again after, so the row says what is left -
    // nothing, unless a download still running has landed since.
    [RelayCommand(CanExecute = nameof(HasSavedData))]
    private async Task DeleteData()
    {
        bool yes = await this.navigator.ConfirmAsync(
            "Delete downloaded data?",
            $"This deletes {this.SavedData} from this device. What you open next downloads again.",
            "Delete");

        if (!yes)
            return;

        // Said where the size is while it runs (code review, 2026-12-15): with the old size still
        // there, nothing showed that the deleting had begun, or when it was done.
        this.SavedData = SettingsViewModel.Deleting;
        await this.data.DeleteAllAsync();
        await this.CountSavedDataAsync();
    }

    private bool HasSavedData() => this.savedBytes > 0;

    private void ChooseTheme(string theme)
    {
        if (string.Equals(theme, this.settings.Theme, StringComparison.Ordinal))
            return;

        this.settings.Theme = theme;
        this.MarkChosenTheme();
        this.Keep();
    }

    // Saved, and put on the app.
    private void Keep()
    {
        this.settings.Save();
        this.navigator.ApplySettings();
    }

    private void MarkChosenTheme()
    {
        foreach (Choice choice in this.Themes)
            choice.IsChosen = string.Equals(choice.Name, this.settings.Theme, StringComparison.Ordinal);
    }
}
