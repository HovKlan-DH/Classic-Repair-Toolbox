using System.Net;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class ImageViewerViewModelTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    // The viewer decodes its pictures with Avalonia's platform. Without it, no picture was shown
    // and nothing was fetched ahead, unless a UI test had started the platform first.
    public ImageViewerViewModelTests() => UiTest.StartPlatform();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // U7's images in PAL: its picture, then its baselines of pins 2 and 40.
    private ImageViewerViewModel ViewerAt(int start)
    {
        BoardFile board = Fixtures.Board();
        return new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", ComponentContent.ImagesOf(board, "U7", "PAL"), start);
    }

    [Fact]
    public void A_baseline_says_what_the_scope_should_read_and_how_it_was_set()
    {
        ImageViewerViewModel viewer = this.ViewerAt(1);

        Assert.Equal("U7 | CPU | 6510", viewer.Title);
        Assert.Equal("2 of 3", viewer.Counter);
        Assert.Equal("Pin 2 - A0", viewer.Heading);
        Assert.Equal(
            ["Expected reading: Pulsing", "Time/div: 50us", "Volts/div: 1V", "Trigger level: 1.5V", "Machine state: BASIC ready"],
            viewer.Lines.Select(l => $"{l.Label}: {l.Value}"));
    }

    [Fact]
    public void A_picture_says_its_name_and_note()
    {
        ImageViewerViewModel viewer = this.ViewerAt(0);

        Assert.Equal("Pinout", viewer.Heading);
        Assert.Equal(["Note: Pin 1 top left."], viewer.Lines.Select(l => $"{l.Label}: {l.Value}"));
    }

    // *** STEPPING TO THE NEXT PICTURE FLICKERED (2026-12-11). *** Each step ran the page's load,
    // whose "Loading..." strip pushed the picture down and back. A step shows none; a picture it
    // cannot show is not left up under the next one's description, and says why.
    [Fact]
    public async Task A_step_shows_no_loading_strip_and_says_what_went_wrong()
    {
        ImageViewerViewModel viewer = this.ViewerAt(0);
        var changed = new List<string?>();
        viewer.PropertyChanged += (_, e) => changed.Add(e.PropertyName);

        this.server.FailWith = HttpStatusCode.ServiceUnavailable;
        await viewer.NextCommand.ExecuteAsync(null);

        Assert.DoesNotContain(nameof(PageViewModel.IsLoading), changed);
        Assert.False(viewer.IsWaiting);
        Assert.Null(viewer.Image);
        Assert.NotNull(viewer.Problem);
    }

    // *** "TRY AGAIN" STAYED GREYED OUT (2026-12-11). *** It runs the page's load, which was still
    // waiting for the picture first opened, stepped away from: a step that failed could not be
    // tried again until that download ended. A later picture stops the wait for an earlier one.
    [Fact]
    public async Task Try_again_works_while_a_picture_stepped_away_from_is_still_coming()
    {
        BoardFile board = Fixtures.Board();
        List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");
        images[1].File = "Scope baseline/not on the board.png";
        var viewer = new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", images, 0);
        var gate = new TaskCompletionSource();
        this.server.FilesGate = gate;
        Task opening = viewer.LoadCommand.ExecuteAsync(null);

        await viewer.NextCommand.ExecuteAsync(null);
        Assert.NotNull(viewer.Problem);

        await opening.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);
        Assert.True(viewer.LoadCommand.CanExecute(null));
        Assert.NotNull(viewer.Problem);
        gate.SetResult();
    }

    // *** STEPPING BACK FETCHED THE PICTURE AFTER, NOT THE ONE BEFORE (2026-12-11). *** The picture
    // fetched ahead was always the next, so swiping back through a chip's baselines waited for each.
    [Fact]
    public async Task Stepping_back_fetches_the_picture_before_ahead()
    {
        BoardFile board = Fixtures.Board();
        board.Files.Add(new StoredFileRow { Name = "Component images/6510.jpg", Sha256 = Fixtures.ImageSha256 });
        List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");
        images[0].File = "Component images/6510.jpg";
        this.server.Put(DataTree.StoredFilePath(Fixtures.ImageSha256, "x.jpg"), Fixtures.ImageBytes);
        var viewer = new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", images, 2);

        await viewer.LoadCommand.ExecuteAsync(null);
        await viewer.PreviousCommand.ExecuteAsync(null);

        for (int waited = 0; !AskedForFirst() && waited < 100; waited++)
            await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.True(AskedForFirst());

        bool AskedForFirst()
        {
            lock (this.server.Requests)
                return this.server.Requests.Any(r => r.Path.EndsWith(".jpg", StringComparison.Ordinal));
        }
    }

    [Fact]
    public async Task Previous_and_next_step_through_the_images_and_stop_at_either_end()
    {
        ImageViewerViewModel viewer = this.ViewerAt(0);

        Assert.False(viewer.PreviousCommand.CanExecute(null));
        await viewer.NextCommand.ExecuteAsync(null);
        await viewer.NextCommand.ExecuteAsync(null);

        Assert.Equal("Pin 40 - RES", viewer.Heading);
        Assert.False(viewer.NextCommand.CanExecute(null));
        Assert.True(viewer.PreviousCommand.CanExecute(null));
    }
}
