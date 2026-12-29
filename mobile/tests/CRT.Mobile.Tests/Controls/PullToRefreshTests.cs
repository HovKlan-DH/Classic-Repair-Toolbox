using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.LogicalTree;
using Avalonia.Threading;
using CRT.Mobile.Controls;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Controls;

// The list pulled down by a finger, as an iPhone's own lists are (owner report, 2026-12-13, of
// Avalonia's RefreshContainer: "really not that fluent"): on a page of the app's navigation,
// with its swipe-back, and touched through Avalonia's own touch device.
public sealed class PullToRefreshTests
{
    // Anywhere on the list, not only near its top edge, and the row the finger went down on is
    // not opened.
    [Fact]
    public void A_pull_from_the_middle_of_the_list_refreshes_and_opens_no_row()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                PullToRefreshTests.Pull(new Touch(window), pull, from: 250, down: 200);

                Assert.Equal(1, refreshes);
                Assert.Empty(tapped);
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The list follows the finger, less and less the further it goes.
    [Fact]
    public void The_list_follows_the_finger_with_give()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);

            try
            {
                var touch = new Touch(window);
                var from = new Point(100, 250);
                var finger = touch.Press(pull, from);
                var offsets = new List<double>();

                for (int step = 1; step <= 60; step++)
                {
                    touch.Move(pull, finger, from + new Vector(0, 2 * step));
                    offsets.Add(pull.Offset);
                }

                // Down by more each step, by less than the finger, and each step's gain smaller.
                Assert.All(offsets.Zip(offsets.Skip(1)), pair => Assert.True(pair.Second >= pair.First));
                Assert.InRange(offsets[^1], 40, 120 - 6);
                Assert.True(offsets[^1] - offsets[^2] < 0.95 * (offsets[10] - offsets[9]));

                touch.Release(pull, finger, from + new Vector(0, 120));
            }
            finally
            {
                window.Close();
            }
        });
    }

    [Fact]
    public void A_short_pull_springs_back_without_refreshing()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                PullToRefreshTests.Pull(new Touch(window), pull, from: 100, down: 60);

                Assert.Equal(0, refreshes);
                Assert.Equal(0, pull.Offset);
                Assert.Empty(tapped);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Let go, the list rests under the spinner until the refresh is done, then goes back up.
    [Fact]
    public void The_list_rests_under_the_spinner_until_the_refresh_is_done()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            var done = new TaskCompletionSource();
            pull.Refresh = () => done.Task;

            try
            {
                PullToRefreshTests.Pull(new Touch(window), pull, from: 100, down: 200);

                Assert.True(pull.IsRefreshing);
                Assert.Equal(PullToRefresh.RestAt, pull.Offset);

                done.SetResult();
                Dispatcher.UIThread.RunJobs();

                Assert.False(pull.IsRefreshing);
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pull past the mark while an earlier refresh still runs starts none - not when that one
    // ends with the finger still down either: one pull, one refresh at most, and one tick.
    [Fact]
    public void A_pull_while_a_refresh_runs_starts_none_when_that_one_ends()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            var done = new TaskCompletionSource();
            int refreshes = 0;
            pull.Refresh = () =>
            {
                refreshes++;
                return done.Task;
            };

            try
            {
                var touch = new Touch(window);
                PullToRefreshTests.Pull(touch, pull, from: 100, down: 200);
                Assert.True(pull.IsRefreshing);

                var start = new Point(pull.Bounds.Width / 2, 100);
                var finger = touch.Press(pull, start);

                for (int step = 1; step <= 100; step++)
                    touch.Move(pull, finger, start + new Vector(0, step * 2));

                Assert.True(pull.Offset >= PullToRefresh.RefreshAt);

                done.SetResult();
                Dispatcher.UIThread.RunJobs();
                Assert.False(pull.IsRefreshing);

                touch.Move(pull, finger, start + new Vector(0, 202));
                touch.Move(pull, finger, start + new Vector(0, 204));
                touch.Release(pull, finger, start + new Vector(0, 204));

                Assert.Equal(1, refreshes);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // In the app's own times - the other tests turn them off: a pull let go short of a refresh
    // glides back up over a third of a second, fast at first and slowing into place, rather than
    // jumping; and a refresh done at once still keeps the list resting under the spinner for the
    // spinner's shortest turn, 0.6 s, before it glides back up.
    [Fact]
    public void A_pull_let_go_glides_back_up_and_a_quick_refresh_still_rests_for_the_spinners_turn()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            pull.GlideTime = TimeSpan.FromMilliseconds(350);
            pull.ShortestSpin = TimeSpan.FromMilliseconds(600);
            int refreshes = 0;
            var spinning = new Stopwatch();
            pull.Refresh = () => { refreshes++; spinning.Start(); return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                PullToRefreshTests.Pull(touch, pull, from: 100, down: 60);
                double letGo = pull.Offset;
                Assert.InRange(letGo, 20, PullToRefresh.RefreshAt - 1);

                UiTest.DrawUntil(() => pull.Offset < letGo - 1);
                Assert.True(pull.Offset > 0, $"Let go at {letGo}, the list jumped to {pull.Offset}.");
                UiTest.Pass(TimeSpan.FromMilliseconds(400));
                Assert.Equal(0, pull.Offset);
                Assert.Equal(0, refreshes);

                // Far enough: the refresh is over at once, the list glides to rest and stays while the
                // spinner turns. Followed frame by frame, and pulled only just far enough: the spinner's
                // time runs from there, and looked at 400 ms after a longer pull's lift, the list was
                // already on its way up on GitHub's slower machine (2026-12-27).
                PullToRefreshTests.Pull(touch, pull, from: 100, down: 160);
                Assert.Equal(1, refreshes);
                Assert.True(pull.IsRefreshing);
                double whileSpinning = pull.Offset;

                while (pull.IsRefreshing)
                {
                    Assert.True(spinning.Elapsed < TimeSpan.FromSeconds(10), "The spinner still turns after 10 seconds.");
                    whileSpinning = pull.Offset;
                    UiTest.Pass(TimeSpan.Zero);
                }

                // A few ms short: a timer counts whole ones.
                Assert.True(spinning.Elapsed > TimeSpan.FromMilliseconds(590), $"The spinner turned {spinning.Elapsed.TotalMilliseconds} ms.");
                Assert.Equal(PullToRefresh.RestAt, whileSpinning);

                UiTest.Pass(TimeSpan.FromMilliseconds(800));
                Assert.Equal(0, pull.Offset);
                Assert.Empty(tapped);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A finger going down on a list scrolled down scrolls it back up, and does not pull it.
    [Fact]
    public void A_finger_on_a_list_scrolled_down_scrolls_it()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 40);
            var list = (ScrollViewer)pull.Child!;
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                // Both held still before they lift: lifted while moving, the list coasted on until the
                // second finger was down, as far as a busy machine let it - on GitHub further than
                // that finger then scrolled it back (2026-12-27).
                PullToRefreshTests.Pull(touch, pull, from: 500, down: -300, held: true);
                double scrolled = list.Offset.Y;
                Assert.True(scrolled > 200, $"Scrolled to {scrolled}.");

                PullToRefreshTests.Pull(touch, pull, from: 200, down: 100, held: true);

                Assert.InRange(list.Offset.Y, 1, scrolled - 50);
                Assert.Equal(0, refreshes);
                Assert.Equal(0, pull.Offset);
                Assert.Empty(tapped);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A finger moving sideways first is going back (NavigationPage's swipe-back), not pulling -
    // even when it then goes down.
    [Fact]
    public void A_finger_moving_sideways_first_does_not_pull()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                var from = new Point(150, 100);
                var finger = touch.Press(pull, from);

                for (int step = 1; step <= 10; step++)
                    touch.Move(pull, finger, from + new Vector(2 * step, 0));

                double pulledAtMost = 0;

                for (int step = 1; step <= 100; step++)
                {
                    touch.Move(pull, finger, from + new Vector(20, 2 * step));
                    pulledAtMost = Math.Max(pulledAtMost, pull.Offset);
                }

                touch.Release(pull, finger, from + new Vector(20, 200));

                Assert.Equal(0, pulledAtMost);
                Assert.Equal(0, refreshes);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Up a little first and then down, the list is pulled, as an iPhone's is.
    [Fact]
    public void A_finger_going_up_a_little_and_then_down_pulls()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                var from = new Point(150, 200);
                var finger = touch.Press(pull, from);

                for (int step = 1; step <= 10; step++)
                    touch.Move(pull, finger, from - new Vector(0, 2 * step));

                for (int step = 1; step <= 110; step++)
                    touch.Move(pull, finger, from + new Vector(0, (2 * step) - 20));

                touch.Release(pull, finger, from + new Vector(0, 200));

                Assert.Equal(1, refreshes);
            }
            finally
            {
                window.Close();
            }
        });
    }

    [Fact]
    public void A_tap_on_a_row_still_opens_it()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);

            try
            {
                var row = (Button)((StackPanel)((ScrollViewer)pull.Child!).Content!).Children[2];
                new Touch(window).Tap(row);

                Assert.Equal(["Row 2"], tapped);
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A second finger mid-pull neither takes the pull over nor taps the row it lands on: the list
    // stays with the first finger, which still pulls it on to a refresh.
    [Fact]
    public void A_second_finger_mid_pull_neither_takes_it_over_nor_taps_its_row()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                var from = new Point(100, 40);
                var first = touch.Press(pull, from);

                for (int step = 1; step <= 30; step++)
                    touch.Move(pull, first, from + new Vector(0, 2 * step));

                double pulled = pull.Offset;
                Assert.InRange(pulled, 1, PullToRefresh.RefreshAt - 1);

                var other = new Point(300, 250);
                var second = touch.Press(pull, other);

                for (int step = 1; step <= 40; step++)
                {
                    touch.Move(pull, second, other + new Vector(0, 2 * step));
                    Assert.Equal(pulled, pull.Offset);
                }

                touch.Release(pull, second, other + new Vector(0, 80));
                Assert.Empty(tapped);
                Assert.Equal(pulled, pull.Offset);

                for (int step = 31; step <= 100; step++)
                    touch.Move(pull, first, from + new Vector(0, 2 * step));

                touch.Release(pull, first, from + new Vector(0, 200));

                Assert.Equal(1, refreshes);
                Assert.Empty(tapped);
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pull the system takes the finger from - Notification Center, pulled down from the
    // screen's top edge, or a call - ends as if it lifted. Still pulling, the list would take no
    // finger again: every touch would be a second finger mid-pull. So the list goes back up,
    // nothing is asked, the row the finger went down on is not tapped, and the next finger taps a
    // row as ever.
    [Fact]
    public void A_pull_the_system_takes_the_finger_from_ends_and_the_list_still_takes_a_tap()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };
            IPointer? pointer = null;
            pull.AddHandler(InputElement.PointerPressedEvent, (_, e) => pointer = e.Pointer, RoutingStrategies.Tunnel, handledEventsToo: true);

            try
            {
                var touch = new Touch(window);
                var from = new Point(100, 40);
                var finger = touch.Press(pull, from);

                for (int step = 1; step <= 30; step++)
                    touch.Move(pull, finger, from + new Vector(0, 2 * step));

                Assert.True(pull.Offset > 0, "The finger did not pull.");

                // As the system takes a touch: its capture goes, and no lift is ever heard.
                pointer!.Capture(null);
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(0, pull.Offset);
                Assert.Equal(0, refreshes);
                Assert.Empty(tapped);

                var row = (Button)((StackPanel)((ScrollViewer)pull.Child!).Content!).Children[2];
                touch.Tap(row);
                Assert.Equal(["Row 2"], tapped);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Rows of buttons in a pull-to-refresh list, on a page of the app's navigation; the rows
    // tapped are listed.
    // A finger must move 6 points down before it pulls - a tap trembles - and from there the list
    // follows it; one moving straight across at a slant pulls as soon as it is as much down as
    // sideways, and one more sideways than down never does.
    [Fact]
    public void A_finger_pulls_once_6_points_down_and_at_least_as_much_down_as_sideways()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            pull.Refresh = () => Task.CompletedTask;

            try
            {
                var touch = new Touch(window);
                var from = new Point(150, 100);

                // Straight down, a point at a time.
                var finger = touch.Press(pull, from);

                for (int down = 1; down <= 5; down++)
                    touch.Move(pull, finger, from + new Vector(0, down));

                Assert.Equal(0, pull.Offset);

                for (int down = 6; down <= 26; down++)
                    touch.Move(pull, finger, from + new Vector(0, down));

                Assert.Equal(pull.Stretched(20), pull.Offset, precision: 6);
                touch.Release(pull, finger, from + new Vector(0, 26));
                Assert.Equal(0, pull.Offset);

                // At a slant: as much down as sideways from 6 points, then straight down.
                finger = touch.Press(pull, from);

                for (int moved = 1; moved <= 6; moved++)
                    touch.Move(pull, finger, from + new Vector(moved, moved));

                for (int down = 7; down <= 26; down++)
                    touch.Move(pull, finger, from + new Vector(6, down));

                Assert.Equal(pull.Stretched(20), pull.Offset, precision: 6);
                touch.Release(pull, finger, from + new Vector(6, 26));
                Assert.Equal(0, pull.Offset);

                // More sideways than down - 8 points across for every 7 down.
                finger = touch.Press(pull, from);

                for (int step = 1; step <= 8; step++)
                    touch.Move(pull, finger, from + new Vector(step, step * 7 / 8.0));

                Assert.Equal(0, pull.Offset);
                touch.Release(pull, finger, from + new Vector(8, 7));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pull let go and taken up again while the list glides back goes on from where the list
    // is - no jump - and the glide stops while the finger holds it. The glide back is slowed to a
    // minute while it is caught: it goes on until the finger takes the pull up, and at its usual
    // 350 ms a frame between the test's two looks at it moved the list 4 points - about one full
    // run in 15 failed.
    [Fact]
    public void A_pull_taken_up_again_as_the_list_glides_back_goes_on_from_where_it_is()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            pull.Refresh = () => Task.CompletedTask;
            pull.GlideTime = TimeSpan.FromSeconds(60);

            try
            {
                var touch = new Touch(window);
                var from = new Point(150, 100);
                var finger = touch.Press(pull, from);

                for (int down = 2; down <= 60; down += 2)
                    touch.Move(pull, finger, from + new Vector(0, down));

                double pulled = pull.Offset;
                Assert.InRange(pulled, 20, PullToRefresh.RefreshAt - 1);
                touch.Release(pull, finger, from + new Vector(0, 60));
                UiTest.Pass(TimeSpan.FromSeconds(1));

                // Caught on its way up: the pull starts where the list is by then.
                finger = touch.Press(pull, from);

                for (int down = 1; down <= 5; down++)
                    touch.Move(pull, finger, from + new Vector(0, down));

                // No jump - the glide may take a last frame first, a few hundredths of a point.
                double caught = pull.Offset;
                Assert.InRange(caught, 1, pulled - 0.5);
                touch.Move(pull, finger, from + new Vector(0, 6));
                Assert.Equal(caught, pull.Offset, tolerance: 0.5);

                for (int down = 7; down <= 26; down++)
                    touch.Move(pull, finger, from + new Vector(0, down));

                double held = pull.Offset;
                Assert.True(held > caught, $"The list went from {caught} to {held}.");

                UiTest.Pass(TimeSpan.FromMilliseconds(500));
                Assert.Equal(held, pull.Offset, precision: 6);

                pull.GlideTime = TimeSpan.FromMilliseconds(350);
                touch.Release(pull, finger, from + new Vector(0, 26));
                UiTest.Pass(TimeSpan.FromMilliseconds(500));
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The list itself goes down with the pull - its rows drawn that much lower - and back up.
    [Fact]
    public void The_lists_rows_go_down_with_the_pull_and_back_up()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            pull.Refresh = () => Task.CompletedTask;
            var row = (Button)((StackPanel)((ScrollViewer)pull.Child!).Content!).Children[0];

            try
            {
                var touch = new Touch(window);
                double top = row.TranslatePoint(default, window)!.Value.Y;
                var from = new Point(150, 100);
                var finger = touch.Press(pull, from);

                for (int down = 2; down <= 40; down += 2)
                    touch.Move(pull, finger, from + new Vector(0, down));

                Assert.True(pull.Offset > 10, $"The list was pulled {pull.Offset}.");
                Assert.Equal(top + pull.Offset, row.TranslatePoint(default, window)!.Value.Y, precision: 3);

                touch.Release(pull, finger, from + new Vector(0, 40));
                Assert.Equal(top, row.TranslatePoint(default, window)!.Value.Y, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** THE SPINNER STOOD STILL ONCE ITS PAGE HAD BEEN OFF THE SCREEN (code review, 2026-12-29) *** -
    // under another page, or as Android made the app a new screen, while the refresh ran on.
    [Fact]
    public void Back_on_the_screen_while_it_refreshes_the_spinner_turns_on()
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, _) = PullToRefreshTests.Show(rows: 5);
            var done = new TaskCompletionSource();
            pull.Refresh = () => done.Task;

            try
            {
                PullToRefreshTests.Pull(new Touch(window), pull, from: 100, down: 200);
                PullToRefreshTests.OffTheScreenAndBack(pull);
                Assert.Equal(PullToRefresh.RestAt, pull.Offset);

                TimeSpan back = pull.TurnedTo;
                UiTest.DrawUntil(() => pull.TurnedTo > back);
                TimeSpan turned = pull.TurnedTo;
                UiTest.DrawUntil(() => pull.TurnedTo > turned);

                done.SetResult();
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(0, pull.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A LIST LEFT AS IT GLID BACK UP HUNG PART WAY DOWN WHEN THE APP WAS OPENED AGAIN (code review,
    // 2026-12-29). *** It is at its top - and so is one with the finger still on it as its page went,
    // which the next finger then pulls from there.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Back_on_the_screen_a_list_left_part_way_down_is_at_its_top(bool held)
    {
        UiTest.Run(() =>
        {
            (Window window, PullToRefresh pull, List<string> tapped) = PullToRefreshTests.Show(rows: 5);
            pull.GlideTime = TimeSpan.FromSeconds(60);
            int refreshes = 0;
            pull.Refresh = () => { refreshes++; return Task.CompletedTask; };

            try
            {
                var touch = new Touch(window);
                var start = new Point(pull.Bounds.Width / 2, 100);
                var finger = touch.Press(pull, start);

                for (int step = 1; step <= 30; step++)
                    touch.Move(pull, finger, start + new Vector(0, step * 2));

                if (!held)
                    touch.Release(pull, finger, start + new Vector(0, 60));

                Assert.True(pull.Offset > 10, $"The list is {pull.Offset} down.");
                PullToRefreshTests.OffTheScreenAndBack(pull);
                Assert.Equal(0, pull.Offset);
                UiTest.Pass(TimeSpan.FromMilliseconds(50));
                Assert.Equal(0, pull.Offset);

                pull.GlideTime = TimeSpan.Zero;
                PullToRefreshTests.Pull(new Touch(window), pull, from: 100, down: 200);
                Assert.Equal((1, 0.0), (refreshes, pull.Offset));
                Assert.Empty(tapped);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Off the page for a few frames, and on it again.
    private static void OffTheScreenAndBack(PullToRefresh pull)
    {
        var page = Assert.IsType<ContentPage>(pull.FindLogicalAncestorOfType<ContentPage>());
        page.Content = null;
        UiTest.Pass(TimeSpan.FromMilliseconds(50));
        Assert.Null(TopLevel.GetTopLevel(pull));
        page.Content = pull;
        Dispatcher.UIThread.RunJobs();
        Assert.NotNull(TopLevel.GetTopLevel(pull));
    }

    private static (Window Window, PullToRefresh Pull, List<string> Tapped) Show(int rows)
    {
        var tapped = new List<string>();
        var panel = new StackPanel();

        for (int row = 0; row < rows; row++)
        {
            var button = new Button { Content = $"Row {row}", Height = 60, HorizontalAlignment = HorizontalAlignment.Stretch };
            button.Click += (_, _) => tapped.Add((string)button.Content!);
            panel.Children.Add(button);
        }

        var pull = new PullToRefresh { GlideTime = TimeSpan.Zero, ShortestSpin = TimeSpan.Zero, Child = new ScrollViewer { Content = panel } };
        Window window = UiTest.ShowInPages(new ContentPage { Content = pull });
        return (window, pull, tapped);
    }

    // A finger put down `from` points from the list's top, moved `down` points (up when less than
    // nought) two at a time, as a hand does, and lifted - held still a moment first when `held`,
    // so that a list it scrolled does not coast on.
    private static void Pull(Touch touch, PullToRefresh pull, double from, double down, bool held = false)
    {
        var start = new Point(pull.Bounds.Width / 2, from);
        var finger = touch.Press(pull, start);
        int steps = (int)Math.Abs(down / 2);

        for (int step = 1; step <= steps; step++)
            touch.Move(pull, finger, start + new Vector(0, down * step / steps));

        if (held)
            UiTest.Pass(TimeSpan.FromMilliseconds(200));

        touch.Release(pull, finger, start + new Vector(0, down));
    }
}
