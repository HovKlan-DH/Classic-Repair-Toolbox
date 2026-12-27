using Avalonia;
using Avalonia.Controls;
using Handlers.Theming;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// BesideOrUnder - the one way a row's buttons stand beside what they stand next to, or under it (code review, 2026-12-10: the
// "Contribute" tab's top line and the component info window's rows each had their own). The rule is TopLineGeometry's; this holds
// where the controls go. The rows themselves: TabDraftsWorkspaceTests, ComponentInfoWindowCaptureButtonsTests and
// ComponentInfoWindowCollectionsTests.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class BesideOrUnderTests
{
    // A row `rowWidth` wide of `columns`, what the buttons stand beside in `besideColumn`, and two buttons 100 wide 6 apart in the last
    // column - laid out in a shown window, as the row's width is its laid-out one.
    private static (Window Window, Grid Row, TextBlock Words, WrapPanel Buttons) Row(double rowWidth, string columns = "*,8,Auto", int besideColumn = 0)
    {
        var words = new TextBlock { Text = "Words" };
        var buttons = new WrapPanel { ItemSpacing = 6 };
        buttons.Children.Add(new Button { Width = 100, Content = "One" });
        buttons.Children.Add(new Button { Width = 100, Content = "Two" });

        var row = new Grid
        {
            Width = rowWidth,
            HorizontalAlignment = Avalonia.Layout.HorizontalAlignment.Left,
            ColumnDefinitions = ColumnDefinitions.Parse(columns),
            RowDefinitions = RowDefinitions.Parse("Auto,Auto,Auto"),
        };

        Grid.SetColumn(words, besideColumn);
        Grid.SetColumn(buttons, row.ColumnDefinitions.Count - 1);
        row.Children.Add(words);
        row.Children.Add(buttons);

        var window = new Window { Width = rowWidth + 100, Content = row };
        window.Show();
        window.UpdateLayout();

        return (window, row, words, buttons);
    }

    // Wide: the buttons in the last column of the words' row, the words ending before the gap.
    [Fact]
    public void Where_the_words_keep_their_least_the_buttons_stand_beside_them()
    {
        UiTest.Run(() =>
        {
            (Window window, Grid row, TextBlock words, WrapPanel buttons) = Row(600);

            Assert.False(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 8));

            Assert.Equal((0, 2, 1), (Grid.GetRow(buttons), Grid.GetColumn(buttons), Grid.GetColumnSpan(buttons)));
            Assert.Equal(1, Grid.GetColumnSpan(words));
            Assert.Equal(default, buttons.Margin);

            window.Close();
        });
    }

    // 300 wide, the buttons 206 and the gap 8: the words would keep 86 of their 160 - so the buttons go under, across every column
    // of the row asked for, the gap given above them, and the words take the whole row. Wide again, everything goes back.
    [Fact]
    public void Where_the_words_would_keep_less_the_buttons_go_under_and_the_words_take_the_row()
    {
        UiTest.Run(() =>
        {
            (Window window, Grid row, TextBlock words, WrapPanel buttons) = Row(300);

            Assert.True(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 5, rowUnder: 2));

            Assert.Equal((2, 0, 3), (Grid.GetRow(buttons), Grid.GetColumn(buttons), Grid.GetColumnSpan(buttons)));
            Assert.Equal(3, Grid.GetColumnSpan(words));
            Assert.Equal(new Thickness(0, 5, 0, 0), buttons.Margin);

            row.Width = 600;
            window.UpdateLayout();

            Assert.False(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 5, rowUnder: 2));
            Assert.Equal((0, 2, 1), (Grid.GetRow(buttons), Grid.GetColumn(buttons), Grid.GetColumnSpan(buttons)));
            Assert.Equal(1, Grid.GetColumnSpan(words));
            Assert.Equal(default, buttons.Margin);

            window.Close();
        });
    }

    // What the buttons stand beside need not start the row - the collection row's drop-down is its third column: beside it ends
    // before the gap, under it reaches the row's end.
    [Fact]
    public void What_stands_further_along_the_row_spans_to_its_end_under()
    {
        UiTest.Run(() =>
        {
            (Window window, Grid row, TextBlock words, WrapPanel buttons) = Row(300, "Auto,6,*,6,Auto", besideColumn: 2);

            Assert.True(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 6));
            Assert.Equal(3, Grid.GetColumnSpan(words));

            row.Width = 800;
            window.UpdateLayout();

            Assert.False(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 6));
            Assert.Equal(1, Grid.GetColumnSpan(words));

            window.Close();
        });
    }

    // Counted by the buttons SHOWN: one hidden, the other alone leaves the words their room; none shown, nothing goes under.
    [Fact]
    public void Only_the_buttons_shown_count()
    {
        UiTest.Run(() =>
        {
            (Window window, Grid row, TextBlock words, WrapPanel buttons) = Row(300);

            buttons.Children[1].IsVisible = false;
            window.UpdateLayout();
            Assert.False(BesideOrUnder.Place(row, words, buttons, leastWidth: 160, gapUnder: 8));

            buttons.Children[0].IsVisible = false;
            window.UpdateLayout();
            Assert.False(BesideOrUnder.Place(row, words, buttons, leastWidth: 1000, gapUnder: 8));

            window.Close();
        });
    }
}
