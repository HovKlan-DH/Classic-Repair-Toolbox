using Avalonia.Media;
using Avalonia.Media.Immutable;
using Avalonia.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// EVERYTHING THE BOARD SAYS ABOUT ONE COMPONENT - the panel under the schematic, as the desktop
// CRT's component window: its title and category line, description and purpose, pictures,
// pins with their oscilloscope baselines, replacement parts, files and links, in the region
// chosen (ComponentContent has the rules).
//
// Its pictures and oscilloscope baselines are one strip of thumbnails, the pictures first (owner
// request, 2026-12-11: the baselines "after the Pictures also, so they are also visible in that
// same strip"), each opening the image viewer at itself. A chip can have 64 baselines, about 3
// MB, so a thumbnail loads only once the strip is scrolled near it (WantThumbnails). A file
// downloads when it is tapped, then opens in the phone's own viewer.
// ###########################################################################################
public sealed partial class ComponentPanel : ObservableObject, IDisposable
{
    // Thumbnails are decoded this many pixels wide: sharp at about 100 points on a phone.
    private const int ThumbnailWidth = 300;

    // How many thumbnails load before the strip says how far it is scrolled: what a phone's width
    // shows, and as many again.
    internal const int FirstThumbnails = 6;

    private readonly DataClient data;
    private readonly INavigator navigator;
    private readonly PhoneSettings settings;
    private readonly BoardFile board;
    private readonly string boardTitle;

    // Cancelled when the region changes or the panel closes: thumbnails and downloads for what
    // is no longer shown stop.
    private CancellationTokenSource shown = new();

    // How many of the strip's thumbnails to load, and the loader's wait for more (WantThumbnails).
    // Kept across regions: the strip stays scrolled where it was.
    private readonly Lock wantedLock = new();
    private int wanted = ComponentPanel.FirstThumbnails;
    private TaskCompletionSource? more;

    // `boardTitle`: the board as the lists named it, which the pictures it opens say they are on.
    public ComponentPanel(DataClient data, INavigator navigator, PhoneSettings settings, BoardFile board, string boardTitle, string label)
    {
        this.data = data;
        this.navigator = navigator;
        this.settings = settings;
        this.board = board;
        this.boardTitle = boardTitle;
        this.Label = label.Trim();

        IReadOnlyList<string> regions = ComponentContent.RegionsOf(board);
        this.Regions = regions.Select(region =>
        {
            (string fill, string ink) = RegionColours.Of(board, regions, region);
            return new Choice(region, this.ChooseRegion)
            {
                Fill = new ImmutableSolidColorBrush(Color.Parse(fill)),
                Ink = new ImmutableSolidColorBrush(Color.Parse(ink)),
            };
        }).ToList();

        string saved = settings.RegionFor(board.BoardId);
        string start = regions.FirstOrDefault(region => string.Equals(region, saved, StringComparison.OrdinalIgnoreCase))
            ?? regions.FirstOrDefault()
            ?? saved;

        this.Show(start);
    }

    public string Label { get; }

    // The board's regions, to switch between - none for a board that has none.
    public IReadOnlyList<Choice> Regions { get; }

    public bool HasRegions => this.Regions.Count > 1;

    [ObservableProperty]
    public partial string Region { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial string Title { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial string CategoryLine { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial string Description { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial string Purpose { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial bool HasNoDetails { get; private set; }

    // The pictures, then the baselines, in the image viewer's order.
    [ObservableProperty]
    public partial IReadOnlyList<PictureItem> Gallery { get; private set; } = [];

    // "Pictures and oscilloscope baselines", or just the one the component has.
    [ObservableProperty]
    public partial string GalleryHeading { get; private set; } = string.Empty;

    [ObservableProperty]
    public partial IReadOnlyList<PinItem> Pins { get; private set; } = [];

    [ObservableProperty]
    public partial string PinsHeading { get; private set; } = "Pins";

    // How many pins open an oscilloscope baseline, said at the top of the panel, which jumps to
    // them (owner request, 2026-12-11: "it should be clear that the user can select a pin and then
    // see the oscilloscope base for it") - empty when none does.
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ComponentPanel.ShowsBaselineBox))]
    public partial string BaselineSummary { get; private set; } = string.Empty;

    // The box with that and the region buttons, which change what it says (owner request,
    // 2026-12-11: the region buttons inside it, "so it is kind of tied together") - there while
    // either is, so the region buttons stay in one place in a region with no baselines.
    public bool ShowsBaselineBox => this.HasRegions || this.BaselineSummary.Length > 0;

    [ObservableProperty]
    public partial IReadOnlyList<FileItem> MeasuringNotes { get; private set; } = [];

    [ObservableProperty]
    public partial IReadOnlyList<ReplacementLine> Replacements { get; private set; } = [];

    [ObservableProperty]
    public partial IReadOnlyList<FileItem> Files { get; private set; } = [];

    [ObservableProperty]
    public partial IReadOnlyList<LinkItem> Links { get; private set; } = [];

    public void Dispose()
    {
        this.shown.Cancel();
        ComponentPanel.DisposeThumbnails(this.Gallery);
        this.Gallery = [];
    }

    // The strip is scrolled so far that its first `count` thumbnails are wanted: they load, in
    // order, after those already loaded. Never fewer than before.
    public void WantThumbnails(int count)
    {
        TaskCompletionSource? waiting;

        lock (this.wantedLock)
        {
            if (count <= this.wanted)
                return;

            this.wanted = count;
            waiting = this.more;
            this.more = null;
        }

        waiting?.TrySetResult();
    }

    private void ChooseRegion(string region)
    {
        if (string.Equals(region, this.Region, StringComparison.Ordinal))
            return;

        this.settings.KeepRegion(this.board.BoardId, region);
        this.settings.Save();
        this.Show(region);
    }

    private void Show(string region)
    {
        this.shown.Cancel();
        this.shown = new CancellationTokenSource();
        ComponentPanel.DisposeThumbnails(this.Gallery);

        this.Region = region;

        foreach (Choice choice in this.Regions)
            choice.IsChosen = string.Equals(choice.Name, region, StringComparison.OrdinalIgnoreCase);

        ComponentRow? row = ComponentContent.RowOf(this.board, this.Label, region);
        this.Title = ComponentContent.TitleOf(this.Label, row);
        this.CategoryLine = ComponentContent.CategoryLine(row);
        this.Description = row?.Description.Trim() ?? string.Empty;
        this.Purpose = row?.Purpose.Trim() ?? string.Empty;

        List<ComponentImageRow> images = ComponentContent.ImagesOf(this.board, this.Label, region);

        this.Gallery = images
            .Select((image, index) => new PictureItem(ComponentContent.ImageHeading(image), image.File, () => this.OpenImages(images, index)))
            .ToList();

        bool hasPictures = images.Any(image => !ComponentContent.IsBaseline(image));
        bool hasBaselines = images.Any(ComponentContent.IsBaseline);
        this.GalleryHeading = (hasPictures, hasBaselines) switch
        {
            (true, true) => "Pictures and oscilloscope baselines",
            (false, true) => "Oscilloscope baselines",
            _ => "Pictures",
        };

        this.Pins = ComponentContent.PinsOf(this.board, this.Label, region, images)
            .Select(line => new PinItem(line, () => this.OpenImages(images, line.FirstImage)))
            .ToList();

        this.PinsHeading = hasBaselines ? "Pins and oscilloscope baselines" : "Pins";
        this.BaselineSummary = this.Pins.Count(pin => pin.HasImage) switch
        {
            0 => string.Empty,
            1 => "Oscilloscope baseline for 1 pin",
            int pins => $"Oscilloscope baselines for {pins} pins",
        };
        this.MeasuringNotes = hasBaselines
            ? ComponentContent.MeasuringNotesOf(this.board, region).Select(note => this.FileItemFor(note.Name, note.File)).ToList()
            : [];

        this.Replacements = ComponentContent.ReplacementsOf(this.board, this.Label, region);
        this.Files = ComponentContent.FilesOf(this.board, this.Label, region).Select(file => this.FileItemFor(file.Name, file.File)).ToList();
        this.Links = ComponentContent.LinksOf(this.board, this.Label, region).Select(link => new LinkItem(link.Name, link.Url, this.navigator)).ToList();

        this.HasNoDetails = row is null && images.Count == 0 && this.Pins.Count == 0 && this.Replacements.Count == 0 &&
                            this.Files.Count == 0 && this.Links.Count == 0;

        _ = this.LoadThumbnailsAsync(this.Gallery, this.shown.Token);
    }

    private Task OpenImages(IReadOnlyList<ComponentImageRow> images, int index) =>
        this.navigator.OpenAsync(new ImageViewerViewModel(this.data, this.board, this.boardTitle, this.Title, images, index));

    private FileItem FileItemFor(string name, string file)
    {
        string title = name.Trim().Length > 0 ? name.Trim() : Path.GetFileNameWithoutExtension(file);
        return new FileItem(title, Path.GetExtension(file).TrimStart('.').ToUpperInvariant(), item => this.OpenFileAsync(item, file));
    }

    private async Task OpenFileAsync(FileItem item, string file)
    {
        CancellationToken cancel = this.shown.Token;
        item.IsOpening = true;
        item.Problem = null;

        try
        {
            string path = await this.data.GetFileAsync(this.board, file, cancel);

            if (!cancel.IsCancellationRequested)
                await this.navigator.OpenFileAsync(path, item.Name);
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            // Another region, or the panel closed, while it downloaded.
        }
        catch (Exception e)
        {
            item.Problem = PageViewModel.ProblemWith(e);
        }
        finally
        {
            item.IsOpening = false;
        }
    }

    // One at a time, in order: the first are the ones on screen. Past those wanted, it waits until
    // the strip is scrolled nearer.
    private async Task LoadThumbnailsAsync(IReadOnlyList<PictureItem> pictures, CancellationToken cancel)
    {
        for (int index = 0; index < pictures.Count; index++)
        {
            if (!await this.WaitUntilWantedAsync(index, cancel))
                return;

            PictureItem picture = pictures[index];

            try
            {
                string path = await this.data.GetFileAsync(this.board, picture.File, cancel);
                Bitmap thumbnail = await Task.Run(() => ComponentPanel.DecodeThumbnail(path), CancellationToken.None);

                // Another region, or closed, while it decoded.
                if (cancel.IsCancellationRequested)
                {
                    thumbnail.Dispose();
                    return;
                }

                picture.Thumbnail = thumbnail;
            }
            catch (Exception) when (!cancel.IsCancellationRequested)
            {
                picture.Problem = "No picture";
            }
            catch (OperationCanceledException)
            {
                return;
            }
            finally
            {
                picture.IsLoading = false;
            }
        }
    }

    // False when the panel closed or changed region first. The wait is shared with the next
    // region's loader, so a cancelled one only stops waiting on it, never ends it.
    private async Task<bool> WaitUntilWantedAsync(int index, CancellationToken cancel)
    {
        while (true)
        {
            Task waiting;

            lock (this.wantedLock)
            {
                if (index < this.wanted)
                    return !cancel.IsCancellationRequested;

                waiting = (this.more ??= new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously)).Task;
            }

            try
            {
                await waiting.WaitAsync(cancel);
            }
            catch (OperationCanceledException)
            {
                return false;
            }
        }
    }

    private static Bitmap DecodeThumbnail(string path)
    {
        using FileStream stream = File.OpenRead(path);
        return Bitmap.DecodeToWidth(stream, ComponentPanel.ThumbnailWidth, BitmapInterpolationMode.MediumQuality);
    }

    private static void DisposeThumbnails(IReadOnlyList<PictureItem> pictures)
    {
        foreach (PictureItem picture in pictures)
        {
            picture.Thumbnail?.Dispose();
            picture.Thumbnail = null;
        }
    }
}

public sealed partial class PictureItem(string name, string file, Func<Task> open) : ObservableObject
{
    public string Name { get; } = name;

    // A name from the board's `files`.
    internal string File { get; } = file;

    [ObservableProperty]
    public partial Bitmap? Thumbnail { get; set; }

    [ObservableProperty]
    public partial bool IsLoading { get; set; } = true;

    [ObservableProperty]
    public partial string? Problem { get; set; }

    [RelayCommand]
    private Task Open() => open();
}

// A pin's row: tapped, its first baseline opens - when it has one.
public sealed partial class PinItem(PinLine line, Func<Task> open) : ObservableObject
{
    public string Pin => line.Pin;

    public string Name => line.Name;

    public string Direction => line.Direction;

    public string Reading => line.Reading;

    public bool HasImage => line.HasImage;

    [RelayCommand(CanExecute = nameof(PinItem.HasImage))]
    private Task Open() => open();
}

public sealed partial class FileItem(string name, string kind, Func<FileItem, Task> open) : ObservableObject
{
    public string Name { get; } = name;

    // "PDF" - what the file is, by its extension.
    public string Kind { get; } = kind;

    [ObservableProperty]
    public partial bool IsOpening { get; set; }

    [ObservableProperty]
    public partial string? Problem { get; set; }

    [RelayCommand]
    private Task Open() => open(this);
}

// ###########################################################################################
// A link from the board data. Only a web address (http, https) opens: the data is written by
// many hands, and another scheme could start a call, a message or another app.
// ###########################################################################################
public sealed partial class LinkItem : ObservableObject
{
    private readonly INavigator navigator;
    private readonly Uri? address;

    public LinkItem(string name, string url, INavigator navigator)
    {
        this.navigator = navigator;
        this.address = LinkItem.WebAddressOf(url);
        this.Name = name.Trim().Length > 0 ? name.Trim() : url.Trim();
        this.Where = this.address?.Host ?? "Not a web address";
    }

    public string Name { get; }

    // "www.ti.com" - where it goes.
    public string Where { get; }

    public bool IsWebAddress => this.address is not null;

    internal static Uri? WebAddressOf(string url) =>
        Uri.TryCreate(url.Trim(), UriKind.Absolute, out Uri? uri) && (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp)
            ? uri
            : null;

    [RelayCommand(CanExecute = nameof(LinkItem.IsWebAddress))]
    private Task Open() => this.navigator.OpenLinkAsync(this.address!);
}
