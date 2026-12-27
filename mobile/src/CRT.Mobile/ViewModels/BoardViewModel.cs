using System.Collections.ObjectModel;
using Avalonia.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// ONE BOARD: its schematics, each with a thumbnail. The board file comes first and the list
// shows at once; the thumbnails follow one by one, as their pictures arrive - and each picture
// is then already on the phone when its schematic is opened.
//
// Once its file is shown, the board is on screen for the usage statistics (UsageReporter): a
// view counts when the page has been open ten seconds - the pages further in are on the same
// board - and not again for this page, however often it is loaded again.
// ###########################################################################################
public sealed partial class BoardViewModel(DataClient data, INavigator navigator, PhoneSettings settings, UsageReporter usage, string hardware, BoardListing listing) : PageViewModel
{
    // Thumbnails are decoded this many pixels wide: sharp across a phone's width.
    private const int ThumbnailWidth = 900;

    private BoardTraces? traces;

    private bool counted;

    // Counts the lists shown: a thumbnail for a list let go is dropped.
    private int list;

    // The board, with its hardware under it - so the page says which was chosen (owner requests,
    // 2026-12-11). The names as the lists gave them, which the board's own file may write
    // otherwise ("250407" for "250407 (long board)"), and the hardware's name from its group: a
    // board listed under the row above has none of its own (HardwareGroups).
    public override string Title => listing.BoardName.Trim();

    public override string Subtitle => hardware;

    // What the pages under this one say they are on: "Commodore 64 | 250407 (long board)".
    private string BoardTitle => $"{hardware} | {this.Title}";

    public ObservableCollection<SchematicItem> Schematics { get; } = [];

    [ObservableProperty]
    public partial string? RevisionText { get; private set; }

    protected override async Task LoadCoreAsync()
    {
        Loaded<BoardFile> loaded = await data.GetBoardAsync(listing.BoardId, this.Closing);
        BoardFile board = loaded.Value;

        this.Notice = PageViewModel.NoticeFor(loaded.From);
        this.RevisionText = DataDate.TextOf(board.RevisionDate);

        if (!this.counted)
        {
            this.counted = true;
            usage.BoardOnScreen(listing.BoardId, this.Closing);
        }

        this.ClearSchematics();

        // One for all the board's pictures: its KiCad data is read once, and a net traced on one
        // picture is traced on the others.
        var traces = new BoardTraces(data, board);
        this.traces = traces;

        var items = board.Schematics
            .Select(schematic => (Row: schematic, Item: new SchematicItem(schematic.Name, () => navigator.OpenAsync(new SchematicViewModel(data, navigator, settings, board, this.BoardTitle, schematic, traces)))))
            .ToList();

        foreach ((_, SchematicItem item) in items)
            this.Schematics.Add(item);

        // Behind the list, never waited for: the page's loading strip is for the board's file only
        // - each thumbnail has its own - or it stayed over the list until the last thumbnail came,
        // and the list jumped up under the finger when it went (2026-12-11).
        _ = this.LoadThumbnailsAsync(board, items, this.list);
    }

    // One at a time, in list order: the first thumbnails are the ones on screen. `list`: the list
    // they are for, which a page closed or loaded again has let go.
    private async Task LoadThumbnailsAsync(BoardFile board, List<(SchematicRow Row, SchematicItem Item)> items, int list)
    {
        foreach ((SchematicRow row, SchematicItem item) in items)
        {
            try
            {
                string path = await data.GetFileAsync(board, row.ImageFile, this.Closing);
                Bitmap thumbnail = await Task.Run(() => BoardViewModel.DecodeThumbnail(path));

                // Let go while it decoded.
                if (list != this.list)
                {
                    thumbnail.Dispose();
                    return;
                }

                item.Thumbnail = thumbnail;
            }
            catch (OperationCanceledException) when (this.Closing.IsCancellationRequested)
            {
                return;
            }
            catch (Exception)
            {
                // One picture missing is no reason to lose the page; the schematic can still be tried.
                item.Problem = "No picture";
            }
            finally
            {
                item.IsLoading = false;
            }
        }
    }

    protected override void OnClosed() => this.ClearSchematics();

    private void ClearSchematics()
    {
        this.list++;

        foreach (SchematicItem item in this.Schematics)
            item.Thumbnail?.Dispose();

        this.Schematics.Clear();
        this.traces?.Dispose();
        this.traces = null;
    }

    private static Bitmap DecodeThumbnail(string path)
    {
        using FileStream stream = File.OpenRead(path);
        return Bitmap.DecodeToWidth(stream, BoardViewModel.ThumbnailWidth, BitmapInterpolationMode.MediumQuality);
    }
}

public sealed partial class SchematicItem(string name, Func<Task> open) : ObservableObject
{
    public string Name { get; } = name;

    [ObservableProperty]
    public partial Bitmap? Thumbnail { get; set; }

    [ObservableProperty]
    public partial bool IsLoading { get; set; } = true;

    [ObservableProperty]
    public partial string? Problem { get; set; }

    [RelayCommand]
    private Task Open() => open();
}
