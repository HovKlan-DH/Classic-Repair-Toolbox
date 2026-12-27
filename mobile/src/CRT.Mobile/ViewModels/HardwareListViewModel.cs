using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// The first page: every hardware the main file lists, and the way to Settings, About and the
// feedback.
public sealed partial class HardwareListViewModel(DataClient data, INavigator navigator, PhoneSettings settings, FeedbackSender feedback, UsageReporter usage) : PageViewModel
{
    // What the list was made from - every field of every row - to see whether a refresh changed it.
    private List<(string BoardId, string HardwareName, string BoardName, string HardwareNotes)>? listed;

    private Task? refreshing;

    // Counts the reads started, and says which was shown last: a read that ends after a newer one
    // was shown changes nothing (code review, 2026-12-15) - the first load, waiting on a slow line
    // until it fell back to the saved copy, put "No connection" over the list a refresh had just
    // shown current.
    private int reads;
    private int shown;

    public override string Title => "Classic Repair Toolbox";

    public ObservableCollection<HardwareItem> Hardware { get; } = [];

    // How much the list holds, on the first page's title card ("7 computers  ·  14 boards"); none
    // until the list has come.
    [ObservableProperty]
    public partial string? Counts { get; private set; }

    protected override Task LoadCoreAsync() => this.ReadListAsync();

    // ###########################################################################################
    // THE LIST ASKED FOR AGAIN, without the page's loading strip: when the app comes back to the
    // screen (MainView.ReturnedToScreenAsync - iOS keeps an app suspended for days, and a board
    // published meanwhile stayed out of the list until the app was ended) and when the list is
    // pulled down (HardwareListPage; owner request, 2026-12-13: "add both the foreground check and
    // pull-to-refresh"). The server answers "not modified" when nothing changed. Asked again while
    // it runs, it is the same refresh.
    // ###########################################################################################
    public Task RefreshAsync()
    {
        if (this.refreshing is { IsCompleted: false } running)
            return running;

        return this.refreshing = this.RunAsync(this.ReadListAsync, showsLoading: false);
    }

    // The rows made anew only when the list changed: made anew each time, the list under a finger
    // would be other buttons, and a refresh as the app comes back would cost a tap just made.
    private async Task ReadListAsync()
    {
        int read = ++this.reads;
        Loaded<MainFile> main = await data.GetMainFileAsync(this.Closing);

        if (read < this.shown)
            return;

        this.shown = read;
        var listing = main.Value.Boards.Select(row => (row.BoardId, row.HardwareName, row.BoardName, row.HardwareNotes)).ToList();

        if (this.listed is null || !this.listed.SequenceEqual(listing))
        {
            this.Hardware.Clear();

            foreach (HardwareGroup group in HardwareGroups.From(main.Value.Boards))
                this.Hardware.Add(new HardwareItem(group, this.OpenAsync));

            this.listed = listing;
            int boards = this.Hardware.Sum(item => item.Group.Boards.Count);
            this.Counts = this.Hardware.Count == 0 ? null : $"{HardwareListViewModel.Count(this.Hardware.Count, "computer")}  ·  {HardwareListViewModel.Count(boards, "board")}";
        }

        this.Notice = PageViewModel.NoticeFor(main.From);
        this.ShowedCurrent();
    }

    // The boards' dates the phone has are read first, so they show with the names (BoardListViewModel).
    private async Task OpenAsync(HardwareItem item)
    {
        var boards = new BoardListViewModel(data, navigator, settings, usage, item.Group);
        await boards.ReadSavedDatesAsync();
        await navigator.OpenAsync(boards);
    }

    private static string Count(int count, string what) => count == 1 ? $"1 {what}" : $"{count} {what}s";

    // Settings, the feedback and About, each a page further in, as rows of the first page's last
    // section, in that order (owner requests, 2026-12-15: About and the feedback moved here from
    // Settings, About after the feedback).
    // About and the feedback under the same bar - the feedback too (owner request, 2026-12-14:
    // "identical to the About, so it has that same header"; it was a sheet sliding up, as the
    // phone writes a mail).
    [RelayCommand]
    private Task OpenSettings() => navigator.OpenAsync(new SettingsViewModel(navigator, settings, data));

    [RelayCommand]
    private Task OpenAbout() => navigator.OpenAsync(new AboutViewModel(navigator));

    [RelayCommand]
    private Task OpenFeedback() => navigator.OpenAsync(new FeedbackViewModel(feedback, settings));
}

public sealed partial class HardwareItem(HardwareGroup group, Func<HardwareItem, Task> open)
{
    public HardwareGroup Group { get; } = group;

    public string Name => this.Group.Name;

    public string Summary => this.Group.Boards.Count == 1 ? "1 board" : $"{this.Group.Boards.Count} boards";

    [RelayCommand]
    private Task Open() => open(this);
}
