using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Controls;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Controls;

public sealed class ZoomImageTests
{
    // *** ON THE IPHONE A PINCH ZOOMED A FRACTION AND STOPPED (2026-12-11). ***
    // NavigationPage's swipe-back took any finger that moved a few points sideways, and the
    // picture lost it. So: the picture inside the pages, as the app shows it, and a pinch whose
    // fingers move sideways - in to twice the zoom, then back out to the whole picture. The zoom
    // is read from a tap's reach, which shrinks as the picture grows.
    [Fact]
    public void A_pinch_inside_the_pages_zooms_all_the_way_in_and_back_out()
    {
        UiTest.Run(() =>
        {
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 2000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, TapCommand = new RelayCommand<ImageTap>(tap => taps.Add(tap!)) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                Assert.True(picture.Bounds.Width > 300, $"The picture was laid out {picture.Bounds.Size}.");

                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double wholeReach = ZoomImageTests.TapReach(touch, picture, middle, taps);

                ZoomImageTests.Pinch(touch, picture, middle, fromSpread: 100, toSpread: 200);
                Assert.Equal(wholeReach / 2, ZoomImageTests.TapReach(touch, picture, middle, taps), precision: 3);

                ZoomImageTests.Pinch(touch, picture, middle, fromSpread: 200, toSpread: 100);
                Assert.Equal(wholeReach, ZoomImageTests.TapReach(touch, picture, middle, taps), precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Center this component after showing the panel ... it should not change zoom level" (owner
    // request, 2026-12-11): the part asked for comes to the middle of what the panel, opening at
    // the same time, leaves of the picture.
    [Fact]
    public void A_part_to_centre_comes_to_the_middle_of_what_the_opened_panel_leaves_at_the_same_zoom()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, GlideTime = TimeSpan.Zero };
            var panel = new Border { Height = 300, IsVisible = false };
            var layout = new Grid { RowDefinitions = new RowDefinitions("*,Auto") };
            layout.Children.Add(picture);
            layout.Children.Add(panel);
            Grid.SetRow(panel, 1);
            Window window = UiTest.ShowInPages(new ContentPage { Content = layout });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                double scale = ZoomImageTests.ScaleOf(picture);
                double fullHeight = picture.Bounds.Height;

                // Low on the picture: centred before the panel took its room, it would stop short
                // at the picture's bottom edge - and stay short; in what the panel leaves, it
                // comes all the way to the middle.
                var part = new Rect(1150, 675, 100, 50);
                picture.CentreOn = new PictureFocus(part);
                panel.IsVisible = true;
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(fullHeight - 300, picture.Bounds.Height, tolerance: 1);
                Assert.Equal(scale, ZoomImageTests.ScaleOf(picture), precision: 6);
                Point centre = picture.OnScreen(part.Center);
                Assert.Equal(picture.Bounds.Width / 2, centre.X, precision: 3);
                Assert.Equal(picture.Bounds.Height / 2, centre.Y, precision: 3);

                // The same part asked for again, after the picture was moved: back in the middle.
                ZoomImageTests.Drag(touch, picture, new Point(100, 100), new Vector(60, 40));
                Assert.NotEqual(picture.Bounds.Width / 2, picture.OnScreen(part.Center).X, precision: 3);
                picture.CentreOn = new PictureFocus(part);
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(picture.Bounds.Width / 2, picture.OnScreen(part.Center).X, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Taken off the screen on its way - as Android makes the app a new one - the picture is where it was
    // going when it is back, as a slide is, not half way there (code review, 2026-12-29).
    [Fact]
    public void A_glide_the_screen_goes_from_is_at_its_end()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, GlideTime = TimeSpan.FromSeconds(60) };
            var page = new ContentPage { Content = picture };
            Window window = UiTest.ShowInPages(page);

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                var part = new Rect(1700, 480, 40, 40);
                picture.CentreOn = new PictureFocus(part);
                UiTest.Pass(TimeSpan.FromMilliseconds(50));
                Assert.True(picture.OnScreen(part.Center).X > middle.X + 1);

                page.Content = null;
                UiTest.Pass(TimeSpan.FromMilliseconds(50));
                page.Content = picture;
                UiTest.Pass(TimeSpan.FromMilliseconds(50));

                Assert.Equal(middle.X, picture.OnScreen(part.Center).X, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A part asked for glides to the middle over a quarter of a second, fast at first and slowing
    // into place, rather than jumping there - every other test turns the glide off. A finger put
    // down while it glides stops it where it is, and the picture stays there.
    [Fact]
    public void A_part_to_centre_glides_to_the_middle_and_a_finger_down_stops_it_where_it_is()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                // A second from here on: a slow machine's frames can be a quarter of one apart.
                Assert.Equal(TimeSpan.FromMilliseconds(250), picture.GlideTime);
                picture.GlideTime = TimeSpan.FromSeconds(1);
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);

                // Far right of the middle, zoomed in.
                var part = new Rect(1700, 480, 40, 40);
                Point from = picture.OnScreen(part.Center);
                Assert.True(from.X - middle.X > 200, $"The part is {from.X - middle.X} right of the middle.");

                picture.CentreOn = new PictureFocus(part);
                UiTest.DrawUntil(() => picture.OnScreen(part.Center).X < from.X - 1);
                double partWay = picture.OnScreen(part.Center).X;
                Assert.True(partWay > middle.X + 1, $"The part jumped from {from.X} to {partWay}, rather than glide to {middle.X}.");

                UiTest.Pass(TimeSpan.FromSeconds(1));
                Assert.Equal(middle.X, picture.OnScreen(part.Center).X, precision: 3);
                Assert.Equal(middle.Y, picture.OnScreen(part.Center).Y, precision: 3);

                // Moved away, asked for again, and a finger down on the way.
                ZoomImageTests.Drag(touch, picture, new Point(100, 100), new Vector(150, 0));
                from = picture.OnScreen(part.Center);
                picture.CentreOn = new PictureFocus(part);
                UiTest.DrawUntil(() => picture.OnScreen(part.Center).X < from.X - 1);

                var finger = touch.Press(picture, new Point(40, 40));
                double stopped = picture.OnScreen(part.Center).X;
                Assert.True(stopped < from.X - 1 && stopped > middle.X + 1, $"With a finger down on its way the part is at {stopped}, from {from.X} to {middle.X}.");

                UiTest.Pass(TimeSpan.FromMilliseconds(300));
                Assert.Equal(stopped, picture.OnScreen(part.Center).X, precision: 3);
                touch.Release(picture, finger, new Point(40, 40));
                UiTest.Pass(TimeSpan.FromMilliseconds(100));
                Assert.Equal(stopped, picture.OnScreen(part.Center).X, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

#if DEBUG
    // CRT_START's "zoom:" (StartShortcut), for the App Store screenshots: that many times the
    // whole picture, the point in the middle.
    [Fact]
    public void The_start_shortcuts_zoom_puts_the_point_in_the_middle_at_times_the_whole_picture()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 2000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                double whole = ZoomImageTests.ScaleOf(picture);
                var spot = new Point(1300, 1000);

                picture.ZoomForStart(spot, 3);

                Assert.Equal(whole * 3, ZoomImageTests.ScaleOf(picture), precision: 6);
                Point centre = picture.OnScreen(spot);
                Assert.Equal(picture.Bounds.Width / 2, centre.X, precision: 3);
                Assert.Equal(picture.Bounds.Height / 2, centre.Y, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }
#endif

    // The whole picture in view: a finger swiped sideways goes to the next picture or the one
    // before (owner request, 2026-12-11), and one moved up or down does neither.
    [Fact]
    public void A_whole_picture_swiped_sideways_goes_to_the_next_or_the_one_before()
    {
        UiTest.Run(() =>
        {
            int next = 0, previous = 0;
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, NextCommand = new RelayCommand(() => next++), PreviousCommand = new RelayCommand(() => previous++) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 6));
                Assert.Equal((1, 0), (next, previous));

                ZoomImageTests.Drag(touch, picture, middle, new Vector(80, 0));
                ZoomImageTests.Drag(touch, picture, middle, new Vector(0, 120));
                Assert.Equal((1, 1), (next, previous));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Zoomed in, a finger on the picture drags it as ever; one beside it - the dark round a wide
    // picture - swipes.
    [Fact]
    public void Zoomed_in_a_finger_on_the_picture_moves_it_and_one_beside_it_swipes()
    {
        UiTest.Run(() =>
        {
            int next = 0;
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(4000, 500), new Vector(96, 96));
            var picture = new ZoomImage
            {
                Source = bitmap,
                NextCommand = new RelayCommand(() => next++),
                TapCommand = new RelayCommand<ImageTap>(tap => taps.Add(tap!)),
            };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Pinch(touch, picture, middle, fromSpread: 50, toSpread: 200);

                // Dragged 80 points left, the picture's pixel under the middle is 80 / zoom further
                // right - the zoom read from a tap's reach (14 points at zoom 1).
                ImageTap before = ZoomImageTests.TapAt(touch, picture, middle, taps);
                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 0));
                ImageTap after = ZoomImageTests.TapAt(touch, picture, middle, taps);
                Assert.Equal(0, next);
                Assert.Equal(80 * before.Reach / 14, after.Point.X - before.Point.X, precision: 1);

                ZoomImageTests.Drag(touch, picture, new Point(middle.X, 20), new Vector(-80, 0));
                Assert.Equal(1, next);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** SWIPING QUICKLY THROUGH BASELINES ZOOMED IN (2026-12-11). ***
    // Avalonia's touch device counts a second touch soon after the first, and near it, as a
    // double click - a swipe included - and the picture took that for a double tap. Two swipes
    // in a row, and a swipe with a tap at once after it, must each do only what they are; two
    // quick taps zoom in and out; two slow ones do not. Zoomed in, a finger on the picture moves
    // it rather than swiping - which tells the zoom here.
    [Fact]
    public void Only_two_quick_taps_are_a_double_tap()
    {
        UiTest.Run(() =>
        {
            int next = 0;
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, NextCommand = new RelayCommand(() => next++) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                var left = new Vector(-80, 0);

                ZoomImageTests.Drag(touch, picture, middle, left);
                ZoomImageTests.Drag(touch, picture, middle, left);
                Assert.Equal(2, next);

                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Drag(touch, picture, middle, left);
                Assert.Equal(3, next);

                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Drag(touch, picture, middle, left);
                Assert.Equal(3, next);

                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Drag(touch, picture, middle, left);
                Assert.Equal(4, next);

                ZoomImageTests.Tap(touch, picture, middle);
                Thread.Sleep(400);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Drag(touch, picture, middle, left);
                Assert.Equal(5, next);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A DOUBLE TAP ZOOMED IN ON THE WRONG SPOT (2026-12-11). *** Its first tap acts at once -
    // a tap waiting for a possible second one was refused by the owner - and on a schematic it
    // opens the component's panel, which moves the picture: the second tap zoomed in on whatever
    // was under the finger by then. It zooms in on the spot the first tap was on, brought under
    // the finger, and is no tap of its own.
    [Fact]
    public void A_double_tap_zooms_in_on_the_spot_its_first_tap_was_on()
    {
        UiTest.Run(() =>
        {
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 2000), new Vector(96, 96));
            var panel = new Border { Height = 300, IsVisible = false };
            var picture = new ZoomImage
            {
                Source = bitmap,
                TapCommand = new RelayCommand<ImageTap>(tap =>
                {
                    taps.Add(tap!);
                    panel.IsVisible = true;
                }),
            };
            var layout = new Grid { RowDefinitions = new RowDefinitions("*,Auto") };
            layout.Children.Add(picture);
            layout.Children.Add(panel);
            Grid.SetRow(panel, 1);
            Window window = UiTest.ShowInPages(new ContentPage { Content = layout });

            try
            {
                var touch = new Touch(window);
                var spot = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                ZoomImageTests.Tap(touch, picture, spot);
                ImageTap first = Assert.Single(taps);
                Dispatcher.UIThread.RunJobs();
                double whole = ZoomImageTests.ScaleOf(picture);
                Assert.NotEqual(spot.Y, picture.OnScreen(first.Point).Y, precision: 3);

                ZoomImageTests.Tap(touch, picture, spot);

                Assert.Single(taps);
                Assert.Equal(4 * whole, ZoomImageTests.ScaleOf(picture), precision: 6);
                Assert.Equal(spot.X, picture.OnScreen(first.Point).X, precision: 3);
                Assert.Equal(spot.Y, picture.OnScreen(first.Point).Y, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A DOUBLE TAP MEANT TO GO OUT WENT IN (2026-12-11). *** Zoomed in slightly with the
    // panel open, its first tap closed the panel, and the picture, given that room, was whole -
    // so the double tap zoomed in. It goes by the picture as it was before the first tap.
    [Fact]
    public void A_double_tap_goes_by_the_zoom_before_its_first_tap()
    {
        UiTest.Run(() =>
        {
            // Tall, so the panel's room changes the whole picture's size.
            using var bitmap = new WriteableBitmap(new PixelSize(1000, 4000), new Vector(96, 96));
            var panel = new Border { Height = 300 };
            var picture = new ZoomImage
            {
                Source = bitmap,
                TapCommand = new RelayCommand<ImageTap>(_ => panel.IsVisible = false),
            };
            var layout = new Grid { RowDefinitions = new RowDefinitions("*,Auto") };
            layout.Children.Add(picture);
            layout.Children.Add(panel);
            Grid.SetRow(panel, 1);
            Window window = UiTest.ShowInPages(new ContentPage { Content = layout });

            try
            {
                var touch = new Touch(window);
                var spot = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double small = ZoomImageTests.ScaleOf(picture);

                window.MouseWheel(picture.TranslatePoint(spot, window)!.Value, new Vector(0, 1));
                Assert.Equal(1.25 * small, ZoomImageTests.ScaleOf(picture), precision: 6);

                ZoomImageTests.Tap(touch, picture, spot);
                Dispatcher.UIThread.RunJobs();
                double whole = Math.Min(picture.Bounds.Width / 1000, picture.Bounds.Height / 4000);
                Assert.True(whole > 1.25 * small, "The panel's room makes the slight zoom whole.");

                ZoomImageTests.Tap(touch, picture, spot);

                Assert.Equal(whole, ZoomImageTests.ScaleOf(picture), precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A PICTURE THAT COULD NOT BE HAD LEFT THE SWIPES DEAD (2026-12-11). *** With no picture
    // a swipe across the viewer did nothing; and a step that brought none either - offline, two
    // baselines in a row not on the phone - was never over: the bar's swipes no longer moved the
    // picture, and the next one to come slid in from that step's side.
    [Fact]
    public void An_empty_viewer_swipes_and_a_step_that_brings_no_picture_ends()
    {
        UiTest.Run(() =>
        {
            int next = 0;
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage
            {
                NextCommand = new AsyncRelayCommand(() =>
                {
                    next++;
                    return Task.CompletedTask;
                }),
            };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 0));
                Assert.Equal(1, next);

                // The picture fits the width: drawn from the left edge, not from the right.
                picture.Source = bitmap;
                Assert.Equal(0, picture.OnScreen(default).X, precision: 3);

                picture.FollowSwipe(30);
                Assert.Equal(30, picture.OnScreen(default).X, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A SWIPE AND A TAP ON THE BAR'S BUTTON AT ONCE BROUGHT THE OLD PICTURE BACK (2026-12-11). ***
    // The swipe's step, its picture dropped for the button's, counted as one that brought none:
    // the picture slid out came back, and the button's then came without sliding in. The swiped
    // step ends once no step is under way.
    [Fact]
    public void A_swiped_step_waits_for_a_later_one_by_the_buttons()
    {
        UiTest.Run(() =>
        {
            var swiped = new TaskCompletionSource();
            var tapped = new TaskCompletionSource();
            using var first = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            using var second = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage
            {
                Source = first,
                NextCommand = new AsyncRelayCommand(() => swiped.Task),
                PreviousCommand = new AsyncRelayCommand(() => tapped.Task),
            };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 0));
                picture.PreviousCommand.Execute(null);
                swiped.SetResult();
                Dispatcher.UIThread.RunJobs();

                // The button's picture comes - sliding in, from the right.
                picture.Source = second;
                Assert.Equal(picture.Bounds.Width, picture.OnScreen(default).X, precision: 3);
                tapped.SetResult();
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Fingers seldom spread along a level line: a pinch at a slant zooms by the fingers' own
    // spread, about the point between them - which stays under them - and both fingers moving
    // together take the picture with them.
    [Fact]
    public void A_pinch_at_a_slant_zooms_about_the_point_between_the_fingers_and_moving_both_pans()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 2000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                // Zoomed in first: the whole picture cannot move, so a pinch from there keeps
                // the picture's edges rather than the point between the fingers.
                ZoomImageTests.Pinch(touch, picture, middle, fromSpread: 50, toSpread: 150);
                double before = ZoomImageTests.ScaleOf(picture);
                Point underMiddle = (middle - picture.OnScreen(default)) / before;
                var slant = new Vector(40, 30);
                var first = touch.Press(picture, middle - slant);
                var second = touch.Press(picture, middle + slant);

                // Spread from 100 points to 200, a finger at a time.
                for (int step = 1; step <= 10; step++)
                {
                    double times = 1 + (step * 0.1);
                    touch.Move(picture, first, middle - (slant * times));
                    touch.Move(picture, second, middle + (slant * times));
                }

                Assert.Equal(2, ZoomImageTests.ScaleOf(picture) / before, precision: 3);
                Assert.Equal(middle.X, picture.OnScreen(underMiddle).X, precision: 2);
                Assert.Equal(middle.Y, picture.OnScreen(underMiddle).Y, precision: 2);

                // Both moved 40 points right and 30 down, a step at a time.
                for (int step = 1; step <= 10; step++)
                {
                    Vector moved = slant * step / 10;
                    touch.Move(picture, first, middle - (slant * 2) + moved);
                    touch.Move(picture, second, middle + (slant * 2) + moved);
                }

                touch.Release(picture, first, middle - slant);
                touch.Release(picture, second, middle + (slant * 3));

                Assert.Equal(2, ZoomImageTests.ScaleOf(picture) / before, precision: 3);
                Assert.Equal(middle.X + 40, picture.OnScreen(underMiddle).X, precision: 2);
                Assert.Equal(middle.Y + 30, picture.OnScreen(underMiddle).Y, precision: 2);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A finger never rests quite still: one that trembles a little - up to 10 points - is still
    // a tap; one that moved further is not, even when it comes back to lift where it went down.
    // The taps are far apart, or the second would be a double tap.
    [Fact]
    public void A_finger_that_trembles_is_still_a_tap_and_one_that_moved_is_not()
    {
        UiTest.Run(() =>
        {
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 2000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, TapCommand = new RelayCommand<ImageTap>(tap => taps.Add(tap!)) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);

                void Trace(Point from, params Vector[] path)
                {
                    var finger = touch.Press(picture, from);

                    foreach (Vector by in path)
                        touch.Move(picture, finger, from + by);

                    touch.Release(picture, finger, from + path[^1]);
                }

                Trace(middle - new Vector(100, 0), new Vector(3, 4));
                Assert.Single(taps);

                Trace(middle + new Vector(100, 0), new Vector(3, 4), new Vector(6, 8));
                Assert.Equal(2, taps.Count);

                Trace(middle, new Vector(6, 8), new Vector(12, 16), new Vector(6, 8), default);
                Assert.Equal(2, taps.Count);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // While swiped, the picture goes with the finger; let go short of a step it slides back, and
    // past one it slides out that way - and the next picture slides in from the other side.
    [Fact]
    public void A_swiped_picture_follows_the_finger_and_slides_back_out_or_in()
    {
        UiTest.Run(() =>
        {
            var step = new TaskCompletionSource();
            int next = 0;
            using var first = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            using var second = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage
            {
                Source = first,
                NextCommand = new AsyncRelayCommand(() =>
                {
                    next++;
                    return step.Task;
                }),
                PreviousCommand = new RelayCommand(() => { }),
            };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double left = picture.OnScreen(default).X;
                double width = picture.Bounds.Width;

                // 30 points: with the finger, then back.
                var finger = touch.Press(picture, middle);

                for (int moved = 2; moved <= 30; moved += 2)
                    touch.Move(picture, finger, middle - new Vector(moved, 0));

                Assert.Equal(left - 30, picture.OnScreen(default).X, precision: 3);
                touch.Release(picture, finger, middle - new Vector(30, 0));
                UiTest.Pass(TimeSpan.FromMilliseconds(400));
                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);
                Assert.Equal(0, next);

                // 80 points: out to the left, where it waits for the next picture.
                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 0));
                UiTest.Pass(TimeSpan.FromMilliseconds(400));
                Assert.Equal(1, next);
                Assert.Equal(left - width, picture.OnScreen(default).X, precision: 3);

                // The step done as its picture comes: that picture still slides all the way in, from
                // the right - a point or two on its way already, where the machine is slow.
                picture.Source = second;
                step.SetResult();
                Dispatcher.UIThread.RunJobs();
                Assert.InRange(picture.OnScreen(default).X, left + (width / 2), left + width);
                UiTest.Pass(TimeSpan.FromMilliseconds(400));
                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A swipe the system takes the finger from (Notification Center, a call) never hears its
    // lift: it slides back with no step, and the next finger swipes as ever - not taken for a
    // second finger beside one long gone.
    [Fact]
    public void A_swipe_the_system_takes_the_finger_from_slides_back_and_the_next_finger_swipes()
    {
        UiTest.Run(() =>
        {
            int next = 0;
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, NextCommand = new RelayCommand(() => next++) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });
            IPointer? pointer = null;
            picture.AddHandler(InputElement.PointerPressedEvent, (_, e) => pointer = e.Pointer, RoutingStrategies.Tunnel, handledEventsToo: true);

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double left = picture.OnScreen(default).X;
                var finger = touch.Press(picture, middle);

                for (int moved = 2; moved <= 40; moved += 2)
                    touch.Move(picture, finger, middle - new Vector(moved, 0));

                Assert.Equal(left - 40, picture.OnScreen(default).X, precision: 3);

                // As the system takes a touch: its capture goes, and no lift is ever heard.
                pointer!.Capture(null);
                UiTest.Pass(TimeSpan.FromMilliseconds(400));

                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);
                Assert.Equal(0, next);

                ZoomImageTests.Drag(touch, picture, middle, new Vector(-80, 0));
                Assert.Equal(1, next);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Two fingers are a pinch, never a tap, however still they kept - and a second finger on a
    // swipe ends it: the picture back where it was, and no step when the fingers lift.
    [Fact]
    public void Two_fingers_are_never_a_tap_and_a_second_finger_ends_a_swipe()
    {
        UiTest.Run(() =>
        {
            int next = 0;
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage
            {
                Source = bitmap,
                NextCommand = new RelayCommand(() => next++),
                TapCommand = new RelayCommand<ImageTap>(tap => taps.Add(tap!)),
            };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double left = picture.OnScreen(default).X;
                var aside = new Vector(50, 0);

                var first = touch.Press(picture, middle - aside);
                var second = touch.Press(picture, middle + aside);
                touch.Release(picture, first, middle - aside);
                touch.Release(picture, second, middle + aside);
                Assert.Empty(taps);

                first = touch.Press(picture, middle);

                for (int moved = 2; moved <= 60; moved += 2)
                    touch.Move(picture, first, middle - new Vector(moved, 0));

                Assert.Equal(left - 60, picture.OnScreen(default).X, precision: 3);
                second = touch.Press(picture, middle + new Vector(0, 100));
                UiTest.Pass(TimeSpan.FromMilliseconds(400));
                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);

                touch.Release(picture, second, middle + new Vector(0, 100));
                touch.Release(picture, first, middle - new Vector(60, 0));
                Assert.Equal(0, next);
                Assert.Empty(taps);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A tap, a finger moved, and a tap on the first one's spot, all quickly: the last is a tap
    // of its own, not the second of a double tap. And with no picture to step to, a finger moved
    // sideways on the whole picture moves nothing.
    [Fact]
    public void A_finger_moved_between_two_taps_keeps_them_from_being_a_double_tap()
    {
        UiTest.Run(() =>
        {
            var taps = new List<ImageTap>();
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, TapCommand = new RelayCommand<ImageTap>(tap => taps.Add(tap!)) };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double left = picture.OnScreen(default).X;
                double scale = ZoomImageTests.ScaleOf(picture);

                ZoomImageTests.Tap(touch, picture, middle);
                var finger = touch.Press(picture, middle);

                for (int moved = 2; moved <= 30; moved += 2)
                    touch.Move(picture, finger, middle + new Vector(moved, 0));

                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);
                touch.Release(picture, finger, middle + new Vector(30, 0));
                ZoomImageTests.Tap(touch, picture, middle);

                Assert.Equal(2, taps.Count);
                Assert.Equal(scale, ZoomImageTests.ScaleOf(picture), precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A touch's time counts from long before - on the phone from its start, here from the
    // window's - so the taps here come a while after it opened: a finger held, then a quick tap,
    // is no double tap; two quick taps are, zooming in 4 times.
    [Fact]
    public void Two_quick_taps_a_while_on_zoom_in_and_a_finger_held_first_does_not()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                double whole = ZoomImageTests.ScaleOf(picture);
                Thread.Sleep(350);

                var finger = touch.Press(picture, middle);
                Thread.Sleep(350);
                touch.Release(picture, finger, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                Assert.Equal(whole, ZoomImageTests.ScaleOf(picture), precision: 6);

                Thread.Sleep(350);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                Assert.Equal(whole * 4, ZoomImageTests.ScaleOf(picture), precision: 6);

                // A third quick tap starts a double tap of its own, not one with the second: the
                // fourth goes back to the whole picture.
                ZoomImageTests.Tap(touch, picture, middle);
                Assert.Equal(whole * 4, ZoomImageTests.ScaleOf(picture), precision: 6);
                ZoomImageTests.Tap(touch, picture, middle);
                Assert.Equal(whole, ZoomImageTests.ScaleOf(picture), precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A part asked for before its picture has come - a schematic still downloading - is centred
    // as soon as the picture is there. Turned sideways the picture fills the width and can be
    // moved up and down, so centring shows.
    [Fact]
    public void A_part_asked_for_before_its_picture_came_is_centred_when_it_comes()
    {
        UiTest.Run(() =>
        {
            var picture = new ZoomImage { GlideTime = TimeSpan.Zero, FillsWidth = true };
            Window window = UiTest.ShowInPages(new ContentPage { Content = picture });

            try
            {
                Size view = picture.Bounds.Size;
                const int Width = 1000;
                int height = (int)(1.25 * view.Height * Width / view.Width);
                using var bitmap = new WriteableBitmap(new PixelSize(Width, height), new Vector(96, 96));
                var part = new Rect(450, height * 0.58, 100, 20);

                picture.CentreOn = new PictureFocus(part);
                Dispatcher.UIThread.RunJobs();
                picture.Source = bitmap;
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(view.Width / Width, ZoomImageTests.ScaleOf(picture), precision: 6);
                Assert.Equal(view.Height / 2, picture.OnScreen(part.Center).Y, precision: 2);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Turned sideways with a component chosen near the top of the board: filling the width shows
    // only the middle of the picture's height, so the picture comes back to the component rather
    // than leaving it above the screen.
    [Fact]
    public void Turned_to_fill_the_width_the_part_asked_for_stays_in_view()
    {
        UiTest.Run(() =>
        {
            var picture = new ZoomImage { GlideTime = TimeSpan.Zero };
            var page = new ContentPage { Content = picture };
            NavigationPage.SetHasNavigationBar(page, false);
            Window window = UiTest.ShowInPages(page);
            (window.Width, window.Height) = (800, 400);
            Dispatcher.UIThread.RunJobs();

            try
            {
                Size view = picture.Bounds.Size;
                const int Width = 1000;
                int height = (int)(1.25 * view.Height * Width / view.Width);
                using var bitmap = new WriteableBitmap(new PixelSize(Width, height), new Vector(96, 96));
                var part = new Rect(450, 10, 100, 20);

                // Whole, the part is in view where it is.
                picture.Source = bitmap;
                picture.CentreOn = new PictureFocus(part);
                Dispatcher.UIThread.RunJobs();
                Assert.InRange(picture.OnScreen(part.Center).Y, 0, view.Height);

                picture.FillsWidth = true;
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(view.Width / Width, ZoomImageTests.ScaleOf(picture), precision: 6);
                Assert.InRange(picture.OnScreen(part.Center).Y, 0, view.Height);

                // Zoomed in elsewhere, it stays where it is: only a fitted picture comes back.
                picture.FillsWidth = false;
                Dispatcher.UIThread.RunJobs();
                var touch = new Touch(window);
                var elsewhere = new Point(view.Width * 0.8, view.Height * 0.8);
                ZoomImageTests.Tap(touch, picture, elsewhere);
                ZoomImageTests.Tap(touch, picture, elsewhere);
                Point corner = picture.OnScreen(new Point(Width, height));
                picture.FillsWidth = true;
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(corner, picture.OnScreen(new Point(Width, height)));

                // Without a part asked for, it fills the width in the middle of the height. (The
                // picture again, to be fitted.)
                picture.FillsWidth = false;
                picture.CentreOn = null;
                picture.Source = null;
                picture.Source = bitmap;
                Dispatcher.UIThread.RunJobs();
                picture.FillsWidth = true;
                Dispatcher.UIThread.RunJobs();

                Assert.Equal((view.Height - (height * view.Width / Width)) / 2, picture.OnScreen(default).Y, precision: 2);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Left to the swipe-back (the schematic sideways), a finger within 20 points of the window's
    // left edge - where Avalonia's swipe-back starts - drawn sideways is taken by it; drawn up or
    // down it still moves the picture, and the picture goes on as before. One further in is kept
    // from the swipe-back, as every finger is when not asked.
    [Fact]
    public void A_finger_at_the_left_edge_is_left_to_the_swipe_back_only_when_asked()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, GlideTime = TimeSpan.Zero };
            var page = new ContentPage { Content = picture };
            NavigationPage.SetHasNavigationBar(page, false);
            Window window = UiTest.ShowInPages(page);
            (window.Width, window.Height) = (800, 400);
            Dispatcher.UIThread.RunJobs();

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                Assert.True(ZoomImageTests.ScaleOf(picture) > 1);

                Point point = new(1000, 500);

                // Not asked: the edge's finger is the picture's, sideways too.
                Point before = picture.OnScreen(point);
                ZoomImageTests.Drag(touch, picture, new Point(10, 200), new Vector(40, 0));
                Assert.Equal(before.X + 40, picture.OnScreen(point).X, precision: 1);

                picture.LeavesEdgeToSwipeBack = true;

                foreach (double x in (double[])[2, 20])
                {
                    // Sideways: the swipe-back takes it after a few points.
                    before = picture.OnScreen(point);
                    ZoomImageTests.Drag(touch, picture, new Point(x, 200), new Vector(40, 0));
                    Assert.InRange(picture.OnScreen(point).X - before.X, 0, 20);

                    // Up or down: the picture's.
                    before = picture.OnScreen(point);
                    ZoomImageTests.Drag(touch, picture, new Point(x, 200), new Vector(0, -40));
                    Assert.Equal(before.Y - 40, picture.OnScreen(point).Y, precision: 1);
                }

                // Further in, kept from the swipe-back: the picture's, sideways too.
                before = picture.OnScreen(point);
                ZoomImageTests.Drag(touch, picture, new Point(22, 200), new Vector(40, 0));
                Assert.Equal(before.X + 40, picture.OnScreen(point).X, precision: 1);

                // A finger the swipe-back took is gone from the picture: one finger moves it, not
                // a pinch with one left behind.
                double scale = ZoomImageTests.ScaleOf(picture);
                before = picture.OnScreen(point);
                ZoomImageTests.Drag(touch, picture, new Point(400, 200), new Vector(-40, 30));
                Assert.Equal(scale, ZoomImageTests.ScaleOf(picture), precision: 9);
                Assert.Equal(before.X - 40, picture.OnScreen(point).X, precision: 6);
                Assert.Equal(before.Y + 30, picture.OnScreen(point).Y, precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Left to the swipe-back, a pinch whose first finger went down at the left edge is still a
    // pinch: once a second finger is down, the edge's finger moving right - as pinching in moves
    // it - is the picture's, not the swipe-back's (code review, 2026-12-15).
    [Fact]
    public void A_pinch_started_at_the_left_edge_is_kept_from_the_swipe_back()
    {
        UiTest.Run(() =>
        {
            using var bitmap = new WriteableBitmap(new PixelSize(2000, 1000), new Vector(96, 96));
            var picture = new ZoomImage { Source = bitmap, GlideTime = TimeSpan.Zero, LeavesEdgeToSwipeBack = true };
            var page = new ContentPage { Content = picture };
            NavigationPage.SetHasNavigationBar(page, false);
            Window window = UiTest.ShowInPages(page);
            (window.Width, window.Height) = (800, 400);
            Dispatcher.UIThread.RunJobs();

            try
            {
                var touch = new Touch(window);
                var middle = new Point(picture.Bounds.Width / 2, picture.Bounds.Height / 2);
                ZoomImageTests.Tap(touch, picture, middle);
                ZoomImageTests.Tap(touch, picture, middle);
                double scale = ZoomImageTests.ScaleOf(picture);

                var edge = new Point(10, 200);
                var other = new Point(700, 200);
                var edgeFinger = touch.Press(picture, edge);
                var otherFinger = touch.Press(picture, other);

                for (int step = 1; step <= 20; step++)
                    touch.Move(picture, edgeFinger, edge + new Vector(step * 2, 0));

                touch.Release(picture, edgeFinger, edge + new Vector(40, 0));
                touch.Release(picture, otherFinger, other);

                Assert.Equal(scale * (650.0 / 690.0), ZoomImageTests.ScaleOf(picture), precision: 6);
            }
            finally
            {
                window.Close();
            }
        });
    }

    private static void Tap(Touch touch, ZoomImage picture, Point at) => touch.Release(picture, touch.Press(picture, at), at);

    // Screen points per picture pixel.
    private static double ScaleOf(ZoomImage picture) => (picture.OnScreen(new Point(1000, 0)).X - picture.OnScreen(default).X) / 1000;

    // One finger from the point, moved by `by` in steps of about 2 points, as a hand does - a
    // 20-point jump gets past the swipe-back that a phone's small steps meet - and lifted.
    private static void Drag(Touch touch, ZoomImage picture, Point from, Vector by)
    {
        var finger = touch.Press(picture, from);
        int steps = Math.Max(1, (int)Math.Ceiling(by.Length / 2));

        for (int step = 1; step <= steps; step++)
            touch.Move(picture, finger, from + (by * step / steps));

        touch.Release(picture, finger, from + by);
    }

    // Two fingers either side of the middle, moving apart or together by turns, as a hand does -
    // each step 10 points sideways, past the swipe-back's threshold. The swipe-back follows the
    // finger pressed last, so it is the one that matters.
    private static void Pinch(Touch touch, ZoomImage picture, Point middle, double fromSpread, double toSpread)
    {
        Point left = new(middle.X - (fromSpread / 2), middle.Y);
        Point right = new(middle.X + (fromSpread / 2), middle.Y);
        var first = touch.Press(picture, left);
        var second = touch.Press(picture, right);

        const int Steps = 5;

        for (int step = 1; step <= Steps; step++)
        {
            double half = (fromSpread + ((toSpread - fromSpread) * step / Steps)) / 2;
            left = new Point(middle.X - half, middle.Y);
            right = new Point(middle.X + half, middle.Y);
            touch.Move(picture, first, left);
            touch.Move(picture, second, right);
        }

        touch.Release(picture, first, left);
        touch.Release(picture, second, right);
    }

    // A tap at the point, and the reach the picture gave it.
    private static double TapReach(Touch touch, ZoomImage picture, Point at, List<ImageTap> taps) =>
        ZoomImageTests.TapAt(touch, picture, at, taps).Reach;

    // A tap at the point, as the picture handed it on.
    private static ImageTap TapAt(Touch touch, ZoomImage picture, Point at, List<ImageTap> taps)
    {
        int before = taps.Count;
        touch.Release(picture, touch.Press(picture, at), at);
        Assert.Equal(before + 1, taps.Count);
        return taps[^1];
    }
}
