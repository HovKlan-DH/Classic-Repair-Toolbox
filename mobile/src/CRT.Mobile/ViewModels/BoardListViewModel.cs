using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// THE BOARDS OF ONE HARDWARE - the main file listed them, so the list shows at once. Each then
// says the date of its data (owner request, 2026-12-11: "the last date of data to be visible"),
// which only the board's own file has: the boards' files are fetched one by one behind the
// list - each about 100 KB as the phone downloads them - and are on the phone when one is
// opened. A board whose file cannot be had shows no date; nothing else is said of it here.
//
// *** THE DATES THE PHONE HAS COME WITH THE NAMES (owner request, 2026-12-12: "can't it be shown
// in the same time as the other text?"). *** Asked of the server only, each date came a round
// trip after the page had slid in, board after board - the copy on the phone notwithstanding. So
// the saved copies' dates are read before the page is shown (ReadSavedDatesAsync - only that
// field, some milliseconds for a list), and the server is asked behind them as before.
//
// *** THE DATE IS ALWAYS THE PHONE'S DATA'S (owner request, 2026-12-12: "The date shown, should
// be the date that the phone data has - not whatever is on the server"). *** A board changed on
// the server is saved on the phone first (DataClient writes the file before it hands it back), and
// only then is its date shown - the date of what opening the board shows. A board whose file is
// not on the phone yet shows no date until it is.
// ###########################################################################################
public sealed class BoardListViewModel : PageViewModel
{
    private readonly DataClient data;
    private readonly INavigator navigator;
    private readonly PhoneSettings settings;
    private readonly UsageReporter usage;

    public BoardListViewModel(DataClient data, INavigator navigator, PhoneSettings settings, UsageReporter usage, HardwareGroup hardware)
    {
        this.data = data;
        this.navigator = navigator;
        this.settings = settings;
        this.usage = usage;
        this.Title = hardware.Name;
        this.Boards = hardware.Boards.Select(board => new BoardItem(board, this.OpenAsync)).ToList();
    }

    public override string Title { get; }

    public IReadOnlyList<BoardItem> Boards { get; }

    // The dates in the copies saved on the phone, before the page is shown (HardwareListViewModel).
    public async Task ReadSavedDatesAsync()
    {
        List<string?> saved = await Task.Run(() => this.Boards.Select(board => this.data.SavedRevisionDate(board.Listing.BoardId)).ToList());

        for (int i = 0; i < saved.Count; i++)
        {
            if (saved[i] is { } date && this.Boards[i].DateText is null)
                this.Boards[i].DateText = DataDate.TextOf(date);
        }
    }

    // The dates as the server has them, while the page is open - never waited for, so no loading
    // strip.
    protected override Task LoadCoreAsync()
    {
        _ = this.ReadDatesAsync(this.Closing);
        return Task.CompletedTask;
    }

    private async Task ReadDatesAsync(CancellationToken closing)
    {
        foreach (BoardItem board in this.Boards)
        {
            try
            {
                Loaded<BoardFile> loaded = await this.data.GetBoardAsync(board.Listing.BoardId, closing);
                board.DateText = DataDate.TextOf(loaded.Value.RevisionDate);
            }
            catch (OperationCanceledException) when (closing.IsCancellationRequested)
            {
                return;
            }
            catch (Exception)
            {
                // Unreachable, or a file that cannot be read: no date for it.
            }
        }
    }

    private Task OpenAsync(BoardItem item) => this.navigator.OpenAsync(new BoardViewModel(this.data, this.navigator, this.settings, this.usage, this.Title, item.Listing));
}

public sealed partial class BoardItem(BoardListing listing, Func<BoardItem, Task> open) : ObservableObject
{
    public BoardListing Listing { get; } = listing;

    public string Name => this.Listing.BoardName.Trim();

    public string Notes => this.Listing.HardwareNotes.Trim();

    public bool HasNotes => this.Notes.Length > 0;

    // "Data from 2026-November-22", once the board's file has been read.
    [ObservableProperty]
    public partial string? DateText { get; set; }

    [RelayCommand]
    private Task Open() => open(this);
}
