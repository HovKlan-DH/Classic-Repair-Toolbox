using Avalonia.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

public sealed record InfoLine(string Label, string Value);

// ###########################################################################################
// A COMPONENT'S IMAGES, ONE AT A TIME, ZOOMABLE - its pictures and its oscilloscope baselines,
// in the panel's order, opened at the one tapped. Under each, what it is: the pin and its
// signal, the reading expected, and how the scope was set (time and volts per division, trigger
// level), with the machine's state and any note.
//
// Stepping on starts the next picture while this one shows, and the one after the step is
// fetched ahead, so going through a chip's baselines does not wait on the network each time.
// A step shows no loading strip over the page, which would push the picture down and back
// (owner report, 2026-12-11: it flickered) - only "Loading..." over the picture, once the next
// one has been a while coming.
// ###########################################################################################
public sealed partial class ImageViewerViewModel : PageViewModel
{
    // How long a step's picture may take before the page says it is coming.
    private static readonly TimeSpan WaitShownAfter = TimeSpan.FromMilliseconds(300);

    private readonly DataClient data;
    private readonly BoardFile board;
    private readonly string boardTitle;
    private readonly string title;
    private readonly IReadOnlyList<ComponentImageRow> images;

    // Counts the pictures asked for: a picture that arrives after another was asked for is
    // dropped. And the steps taken: only the last says when it is done.
    private int asked;
    private int steps;

    // The way the last step went: +1 on, -1 back. The picture fetched ahead is the next that way,
    // so swiping back through a chip's baselines does not wait for each (2026-12-11).
    private int heading = 1;

    // The wait for the picture asked for last, which a later ask stops: the page's first load,
    // left waiting for a picture stepped away from, held the page's LoadCommand - and with it
    // "Try again" - until that download ended (2026-12-11).
    private CancellationTokenSource? waiting;

    // `title`: the component's, as its panel heads it - "U32 | Phase detector | 4044"; and
    // `boardTitle` the board's, as the lists named it, said under it.
    public ImageViewerViewModel(DataClient data, BoardFile board, string boardTitle, string title, IReadOnlyList<ComponentImageRow> images, int start)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(start);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(start, images.Count);

        this.data = data;
        this.board = board;
        this.boardTitle = boardTitle;
        this.title = title;
        this.images = images;
        this.Index = start;
    }

    public override string Title => this.title;

    public override string Subtitle => this.boardTitle;

    // A step's picture is taking a while.
    [ObservableProperty]
    public partial bool IsWaiting { get; private set; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ImageViewerViewModel.Counter), nameof(ImageViewerViewModel.Heading), nameof(ImageViewerViewModel.Lines))]
    [NotifyCanExecuteChangedFor(nameof(ImageViewerViewModel.PreviousCommand), nameof(ImageViewerViewModel.NextCommand))]
    public partial int Index { get; private set; }

    [ObservableProperty]
    public partial Bitmap? Image { get; private set; }

    // "3 of 41"
    public string Counter => $"{this.Index + 1} of {this.images.Count}";

    // "Pin 2 - A0", or a picture's name.
    public string Heading => ComponentContent.ImageHeading(this.images[this.Index]);

    public IReadOnlyList<InfoLine> Lines
    {
        get
        {
            ComponentImageRow image = this.images[this.Index];
            var lines = new List<InfoLine>();

            ImageViewerViewModel.Add(lines, "Expected reading", image.ExpectedOscilloscopeReading);
            ImageViewerViewModel.Add(lines, "Time/div", image.TimeDiv);
            ImageViewerViewModel.Add(lines, "Volts/div", image.VoltsDiv);
            ImageViewerViewModel.Add(lines, "Trigger level", image.TriggerLevel);
            ImageViewerViewModel.Add(lines, "Machine state", image.MachineState);
            ImageViewerViewModel.Add(lines, "Note", image.Note);

            return lines;
        }
    }

    protected override async Task LoadCoreAsync()
    {
        int request = ++this.asked;
        int index = this.Index;

        this.waiting?.Cancel();
        using var waiting = CancellationTokenSource.CreateLinkedTokenSource(this.Closing);
        this.waiting = waiting;

        try
        {
            // Only the wait is stopped: the download goes on, into the phone's copy.
            string path = await this.data.GetFileAsync(this.board, this.images[index].File, waiting.Token);
            Bitmap image = await Task.Run(() => new Bitmap(path), CancellationToken.None);

            // Closed, or stepped on, while it decoded.
            if (request != this.asked || this.Closing.IsCancellationRequested)
            {
                image.Dispose();
                return;
            }

            this.Image?.Dispose();
            this.Image = image;
        }
        catch (Exception) when (request != this.asked)
        {
            // A picture nobody waits for any more: its problem is nobody's either.
            return;
        }
        catch (Exception) when (!this.Closing.IsCancellationRequested)
        {
            // The picture shown is not the one the bar under it describes any more.
            Bitmap? shown = this.Image;
            this.Image = null;
            shown?.Dispose();
            throw;
        }
        finally
        {
            if (this.waiting == waiting)
                this.waiting = null;
        }

        _ = this.FetchAheadAsync(index + this.heading);
    }

    protected override void OnClosed()
    {
        Bitmap? image = this.Image;
        this.Image = null;
        image?.Dispose();
    }

    private bool CanGoBack() => this.Index > 0;

    private bool CanGoOn() => this.Index < this.images.Count - 1;

    // A step while the last one's picture is still coming is taken: swiping quickly through a
    // chip's baselines goes on to the one after, and the picture skipped is dropped.
    [RelayCommand(CanExecute = nameof(ImageViewerViewModel.CanGoBack), AllowConcurrentExecutions = true)]
    private Task Previous() => this.StepTo(this.Index - 1);

    [RelayCommand(CanExecute = nameof(ImageViewerViewModel.CanGoOn), AllowConcurrentExecutions = true)]
    private Task Next() => this.StepTo(this.Index + 1);

    private async Task StepTo(int index)
    {
        this.heading = index < this.Index ? -1 : 1;
        this.Index = index;
        int step = ++this.steps;
        Task loading = this.RunAsync(this.LoadCoreAsync, showsLoading: false);

        try
        {
            if (await Task.WhenAny(loading, Task.Delay(ImageViewerViewModel.WaitShownAfter)) != loading && step == this.steps)
                this.IsWaiting = true;

            await loading;
        }
        finally
        {
            if (step == this.steps)
                this.IsWaiting = false;
        }
    }

    // On the phone before it is asked for - a problem with it is met when it is.
    private async Task FetchAheadAsync(int index)
    {
        if (index < 0 || index >= this.images.Count)
            return;

        try
        {
            await this.data.GetFileAsync(this.board, this.images[index].File, this.Closing);
        }
        catch (Exception)
        {
            // Said when the picture itself is asked for.
        }
    }

    private static void Add(List<InfoLine> lines, string label, string value)
    {
        if (value.Trim() is { Length: > 0 } text)
            lines.Add(new InfoLine(label, text));
    }
}
