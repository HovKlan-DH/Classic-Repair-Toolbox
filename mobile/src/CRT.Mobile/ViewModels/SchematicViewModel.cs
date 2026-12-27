using Avalonia;
using Avalonia.Media;
using Avalonia.Media.Immutable;
using Avalonia.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// ONE SCHEMATIC, TO ZOOM AND TAP. A tap on a component marks every rectangle it has on this
// schematic, and opens the panel of everything the board says about it (ComponentPanel) under
// the schematic, as tall as it was last dragged; a tap on that component again, or beside every
// component, closes it.
//
// A PICTURE SHOWING A KiCad VIEW - a side of the board, or a sheet - also shows its traces
// (PictureTraces, the owner's request, 2026-12-11), loaded once the picture is in:
//   - a tapped component's traces, up to the next component;
//   - a tap on a trace that is no component's - a track, a via, a wire - traces that whole net,
//     on every picture of the board (BoardTraces), until it is tapped again or cleared. A
//     component's rectangle wins over the copper under it: a tap is for the component first.
// ###########################################################################################
public sealed partial class SchematicViewModel : PageViewModel
{
    // A trace is picked by a tap within half the reach a component has - closer to the finger.
    private const double TraceReachShare = 0.5;

    private readonly DataClient data;
    private readonly INavigator navigator;
    private readonly PhoneSettings settings;
    private readonly BoardFile board;
    private readonly string boardTitle;
    private readonly SchematicRow schematic;
    private readonly BoardTraces traces;
    private readonly IReadOnlyList<HighlightRow> highlights;

    private PictureTraces? picture;
    private string? selectedLabel;
    private int drawing;

    // `boardTitle`: the board as the lists named it, said under the page's title.
    public SchematicViewModel(DataClient data, INavigator navigator, PhoneSettings settings, BoardFile board, string boardTitle, SchematicRow schematic, BoardTraces traces)
    {
        this.data = data;
        this.navigator = navigator;
        this.settings = settings;
        this.board = board;
        this.boardTitle = boardTitle;
        this.schematic = schematic;
        this.traces = traces;
        this.highlights = board.Highlights.Where(h => h.Schematic == schematic.Name).ToList();

        Color color = HighlightStyle.ColorOf(schematic.HighlightColor);
        this.HighlightFill = new ImmutableSolidColorBrush(color, HighlightStyle.OpacityOf(schematic.HighlightOpacity));
        this.HighlightStroke = new ImmutableSolidColorBrush(color);

        this.traces.TracedChanged += this.OnTracedChanged;
    }

    public override string Title => this.schematic.Name;

    public override string Subtitle => this.boardTitle;

    public IBrush HighlightFill { get; }

    public IBrush HighlightStroke { get; }

    [ObservableProperty]
    public partial Bitmap? Image { get; private set; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(SchematicViewModel.ShowsHint))]
    public partial ComponentPanel? Selected { get; private set; }

    [ObservableProperty]
    public partial IReadOnlyList<Rect> SelectedRects { get; private set; } = [];

    // Where the picture centres the chosen component, at the zoom it is at (owner request,
    // 2026-12-11): the rectangle tapped - a component may have several, far apart - or, chosen
    // another way, all of them.
    [ObservableProperty]
    public partial PictureFocus? CentreOn { get; private set; }

    // The KiCad traces drawn over the picture now.
    [ObservableProperty]
    public partial TraceDrawing? Traces { get; private set; }

    // "Loading the traces ...", or why there are none - null when there is nothing to say.
    [ObservableProperty]
    public partial string? TraceNote { get; private set; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(SchematicViewModel.Hint))]
    public partial bool HasTraces { get; private set; }

    // The nets traced by a tap, as KiCad's names read ("/RESET").
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(SchematicViewModel.ShowsTraced))]
    public partial string? TracedText { get; private set; }

    public bool ShowsTraced => this.TracedText is not null;

    public bool ShowsHint => this.Selected is null;

    public string Hint => this.HasTraces
        ? "Tap a component to see what it is, or a trace to follow it. Pinch or double-tap to zoom."
        : "Tap a component to see what it is. Pinch or double-tap to zoom.";

    // How much of the page the component panel takes (SheetSize) - remembered once a drag ends.
    public double SheetShare => this.settings.SheetShare;

    public void Select(string boardLabel) => this.Select(boardLabel, near: null);

    private void Select(string boardLabel, Point? near)
    {
        List<Rect> rects = this.highlights
            .Where(h => h.BoardLabel == boardLabel)
            .Select(HighlightHitTest.RectOf)
            .ToList();

        this.SelectedRects = rects;
        this.CentreOn = rects.Count == 0
            ? null
            : new PictureFocus(near is { } point
                ? rects.MinBy(rect => HighlightHitTest.DistanceTo(rect, point))
                : rects.Aggregate((all, rect) => all.Union(rect)));

        this.Selected?.Dispose();
        this.Selected = new ComponentPanel(this.data, this.navigator, this.settings, this.board, this.boardTitle, boardLabel);
        this.selectedLabel = boardLabel.Trim();
        this.Redraw();
    }

    public void KeepSheetShare(double share)
    {
        this.settings.SheetShare = SheetSize.Clamp(share);
        this.settings.Save();
    }

    // ###########################################################################################
    // "KEEP SCREEN ON", the toggle over the schematic (owner request, 2026-12-15: "fast and easy to
    // toggle ... remember its toggle state in general, working for all schematic images"): one
    // setting for every schematic, kept in the phone's settings, which MainView puts on the phone
    // (MainView.KeepsScreenOn). A tap says for a moment what it did, beside the toggle - its icon
    // alone may not.
    // ###########################################################################################
    public bool KeepsScreenOn => this.settings.KeepScreenOn;

    // What VoiceOver calls the toggle: its state too, which the screen shows only as its colour
    // (code review, 2026-12-15).
    public string KeepScreenOnName => this.KeepsScreenOn ? "Keep screen on: on" : "Keep screen on: off";

    // What the last tap on the toggle did, while NoteShows - else null.
    [ObservableProperty]
    public partial string? ScreenNote { get; private set; }

    // How long a note shows: 2 seconds - in a test, until the test says.
    internal Func<Task> NoteShows { get; set; } = () => Task.Delay(TimeSpan.FromSeconds(2));

    private int screenNotes;

    [RelayCommand]
    private void ToggleKeepScreenOn()
    {
        this.settings.KeepScreenOn = !this.settings.KeepScreenOn;
        this.settings.Save();
        this.navigator.ApplyKeepScreenOn();
        this.OnPropertyChanged(nameof(SchematicViewModel.KeepsScreenOn));
        this.OnPropertyChanged(nameof(SchematicViewModel.KeepScreenOnName));
        this.ScreenNote = this.KeepsScreenOn ? "Screen stays on" : "Screen sleeps as usual";
        _ = this.HideScreenNoteAsync(++this.screenNotes);
    }

    // Gone when its time is up - unless a tap since has said something else.
    private async Task HideScreenNoteAsync(int note)
    {
        await this.NoteShows();

        if (note == this.screenNotes)
            this.ScreenNote = null;
    }

    // Traces a net as a tap on it would - the debug start shortcut's way to it.
    public void Trace(string net) => this.traces.Toggle(NetNames.Normalize(net));

    protected override async Task LoadCoreAsync()
    {
        string path = await this.data.GetFileAsync(this.board, this.schematic.ImageFile, this.Closing);
        Bitmap image = await Task.Run(() => new Bitmap(path));

        // Closed while it decoded: nobody will look at it.
        if (this.Closing.IsCancellationRequested)
        {
            image.Dispose();
            return;
        }

        this.Image?.Dispose();
        this.Image = image;

        if (this.picture is null && this.traces.MayShow(this.schematic))
            _ = this.LoadTracesAsync(new Size(image.PixelSize.Width, image.PixelSize.Height));
    }

    // The last drawing asked for - for the tests to wait on.
    internal Task Drawn { get; private set; } = Task.CompletedTask;

    // The board's KiCad data, after the picture - the picture is usable while it comes.
    internal async Task LoadTracesAsync(Size image)
    {
        this.TraceNote = "Loading the KiCad traces ...";

        try
        {
            KiCadProject project = await this.traces.LoadAsync().WaitAsync(this.Closing);
            this.picture = PictureTraces.For(project, this.board, this.schematic, image);
            this.TraceNote = null;
            this.HasTraces = this.picture is not null;
            this.OnTracedChanged(this, EventArgs.Empty);
        }
        catch (OperationCanceledException) when (this.Closing.IsCancellationRequested)
        {
            // The page was closed.
        }
        catch (Exception e)
        {
            this.TraceNote = $"The KiCad traces could not be loaded. {PageViewModel.ProblemWith(e)}";
        }
    }

    protected override void OnClosed()
    {
        this.traces.TracedChanged -= this.OnTracedChanged;

        Bitmap? image = this.Image;
        this.Image = null;
        image?.Dispose();

        this.Selected?.Dispose();
        this.Selected = null;
    }

    // A tap on the chosen component again lets it go, as one beside every component does (owner
    // request, 2026-12-11: "when I tap the component again (when it is selected) ... so it will
    // toggle") - on any of its rectangles.
    [RelayCommand]
    private void SelectAt(ImageTap tap)
    {
        if (HighlightHitTest.LabelAt(this.highlights, tap.Point, tap.Reach) is { } label)
        {
            if (label.Trim() == this.selectedLabel)
                this.ClearSelection();
            else
                this.Select(label, tap.Point);
        }
        else if (this.picture?.NetAt(tap.Point, tap.Reach * SchematicViewModel.TraceReachShare) is { } net)
            this.traces.Toggle(net);
        else
            this.ClearSelection();
    }

    [RelayCommand]
    private void ClearSelection()
    {
        this.Selected?.Dispose();
        this.Selected = null;
        this.SelectedRects = [];
        this.CentreOn = null;
        this.selectedLabel = null;
        this.Redraw();
    }

    [RelayCommand]
    private void ClearTraced() => this.traces.ClearTraced();

    private void OnTracedChanged(object? sender, EventArgs e)
    {
        this.TracedText = this.traces.Traced.Count == 0
            ? null
            : string.Join(", ", this.traces.Traced.Select(NetNames.Readable).Order(StringComparer.OrdinalIgnoreCase));

        this.Redraw();
    }

    private void Redraw()
    {
        if (this.picture is { } traces)
            this.Drawn = this.RedrawAsync(traces);
    }

    // Worked out away from the UI - a component's traces walk its nets' copper - and only the
    // last asked for is shown.
    private async Task RedrawAsync(PictureTraces traces)
    {
        int asked = ++this.drawing;
        IReadOnlySet<string> references = this.selectedLabel is { Length: > 0 } label
            ? new HashSet<string>([label], StringComparer.OrdinalIgnoreCase)
            : new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var traced = new HashSet<string>(this.traces.Traced, StringComparer.OrdinalIgnoreCase);

        try
        {
            TraceDrawing drawn = await Task.Run(() => traces.Draw(references, traced));

            if (asked == this.drawing && !this.Closing.IsCancellationRequested)
            {
                this.Traces = drawn;

                // An earlier drawing's failure is over.
                this.TraceNote = null;
            }
        }
        catch (Exception e)
        {
            // A board's data that cannot be drawn costs its traces, not the page - said for the
            // drawing last asked for only.
            if (asked == this.drawing)
                this.TraceNote = $"The KiCad traces could not be drawn: {e.Message}";
        }
    }
}
