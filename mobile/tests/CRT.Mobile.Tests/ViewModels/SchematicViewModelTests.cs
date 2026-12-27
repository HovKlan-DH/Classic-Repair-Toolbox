using Avalonia;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class SchematicViewModelTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    private SchematicViewModel BoardLayout()
    {
        BoardFile board = Fixtures.Board();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        return new SchematicViewModel(data, new RecordingNavigator(), this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
    }

    [Fact]
    public void A_tap_on_a_component_marks_every_rectangle_it_has_on_this_schematic_only_and_opens_its_panel()
    {
        SchematicViewModel page = this.BoardLayout();

        page.SelectAtCommand.Execute(new ImageTap(new Point(150, 220), Reach: 5));

        Assert.Equal([new Rect(100, 200, 300, 80), new Rect(900, 200, 40, 40)], page.SelectedRects);
        Assert.Equal("U7 | CPU | 6510", page.Selected?.Title);
        Assert.False(page.ShowsHint);
    }

    [Fact]
    public void A_tap_beside_every_component_closes_the_panel()
    {
        SchematicViewModel page = this.BoardLayout();
        page.Select("U7");

        page.SelectAtCommand.Execute(new ImageTap(new Point(3000, 3000), Reach: 5));

        Assert.Null(page.Selected);
        Assert.Empty(page.SelectedRects);
        Assert.Null(page.CentreOn);
        Assert.True(page.ShowsHint);
    }

    // The picture centres the rectangle the finger chose - U7 has two, far apart - and, chosen
    // another way, all of them; chosen so again, it centres them again.
    [Fact]
    public void A_chosen_component_is_centred_on_the_rectangle_tapped_or_on_all_of_them()
    {
        SchematicViewModel page = this.BoardLayout();

        page.SelectAtCommand.Execute(new ImageTap(new Point(905, 210), Reach: 5));
        Assert.Equal(new Rect(900, 200, 40, 40), page.CentreOn?.Area);

        page.Select("U7");
        PictureFocus all = Assert.IsType<PictureFocus>(page.CentreOn);
        Assert.Equal(new Rect(100, 200, 840, 80), all.Area);

        page.Select("U7");
        Assert.NotSame(all, page.CentreOn);
    }

    // *** A TAP ON THE CHOSEN COMPONENT CHOSE IT AGAIN (owner request, 2026-12-11). *** It lets
    // it go - on any of its rectangles - and the next tap chooses it again.
    [Fact]
    public void A_tap_on_the_chosen_component_again_lets_it_go()
    {
        SchematicViewModel page = this.BoardLayout();

        page.SelectAtCommand.Execute(new ImageTap(new Point(150, 220), Reach: 5));
        Assert.NotNull(page.Selected);

        page.SelectAtCommand.Execute(new ImageTap(new Point(905, 210), Reach: 5));
        Assert.Null(page.Selected);
        Assert.Empty(page.SelectedRects);
        Assert.Null(page.CentreOn);
        Assert.True(page.ShowsHint);

        page.SelectAtCommand.Execute(new ImageTap(new Point(905, 210), Reach: 5));
        Assert.Equal("U7 | CPU | 6510", page.Selected?.Title);
    }

    [Fact]
    public void The_panel_opens_as_tall_as_it_was_last_left()
    {
        SchematicViewModel page = this.BoardLayout();

        page.KeepSheetShare(0.7);
        Assert.Equal(0.7, this.BoardLayout().SheetShare);

        page.KeepSheetShare(5);
        Assert.Equal(0.9, this.BoardLayout().SheetShare);
    }

    // Kept in the settings file at once - iOS may end a suspended app without a word.
    [Fact]
    public void The_panels_height_is_still_kept_when_the_app_starts_again()
    {
        string path = Path.Combine(this.cache.Path, "settings.json");
        BoardFile board = Fixtures.Board();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        var page = new SchematicViewModel(data, new RecordingNavigator(), PhoneSettings.Load(path), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));

        page.KeepSheetShare(0.7);

        Assert.Equal(0.7, PhoneSettings.Load(path).SheetShare);
    }

    // "Keep screen on" is one choice for every schematic, kept at once and put on the app (MainView
    // pauses the phone's Auto-Lock), and a tap says for a moment what it did.
    [Fact]
    public async Task Keep_screen_on_is_one_choice_for_every_schematic_kept_at_once_and_said_for_a_moment()
    {
        string path = Path.Combine(this.cache.Path, "settings.json");
        BoardFile board = Fixtures.Board();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        var navigator = new RecordingNavigator();
        PhoneSettings settings = PhoneSettings.Load(path);
        var notes = new List<TaskCompletionSource>();
        var page = new SchematicViewModel(data, navigator, settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board))
        {
            NoteShows = () =>
            {
                var shown = new TaskCompletionSource();
                notes.Add(shown);
                return shown.Task;
            },
        };
        var changed = new List<string?>();
        page.PropertyChanged += (_, e) => changed.Add(e.PropertyName);
        Assert.False(page.KeepsScreenOn);
        Assert.Null(page.ScreenNote);

        page.ToggleKeepScreenOnCommand.Execute(null);

        Assert.True(page.KeepsScreenOn);
        Assert.Contains(nameof(SchematicViewModel.KeepsScreenOn), changed);
        Assert.Equal("Screen stays on", page.ScreenNote);
        Assert.Equal(1, navigator.KeepScreenOnApplied);
        Assert.Equal(0, navigator.SettingsApplied);
        Assert.True(PhoneSettings.Load(path).KeepScreenOn);
        Assert.True(new SchematicViewModel(data, navigator, settings, board, Fixtures.BoardTitle, board.Schematics[1], new BoardTraces(data, board)).KeepsScreenOn);

        // Tapped again before the first note went: the first note's time running out leaves the
        // second, which goes when its own time is up.
        page.ToggleKeepScreenOnCommand.Execute(null);
        Assert.False(page.KeepsScreenOn);
        Assert.Equal("Screen sleeps as usual", page.ScreenNote);
        Assert.False(PhoneSettings.Load(path).KeepScreenOn);
        Assert.Equal(2, notes.Count);

        notes[0].SetResult();
        await Task.Delay(100, TestContext.Current.CancellationToken);
        Assert.Equal("Screen sleeps as usual", page.ScreenNote);

        notes[1].SetResult();
        using var waited = new CancellationTokenSource(TimeSpan.FromSeconds(5));

        while (page.ScreenNote is not null)
            await Task.Delay(10, waited.Token);
    }

    [Fact]
    public void The_schematic_colours_its_rectangles_as_the_board_says()
    {
        SchematicViewModel page = this.BoardLayout();

        Assert.Equal(0.30, ((Avalonia.Media.ISolidColorBrush)page.HighlightFill).Opacity, precision: 6);
        Assert.Equal(Avalonia.Media.Colors.Red, ((Avalonia.Media.ISolidColorBrush)page.HighlightStroke).Color);
    }
}
