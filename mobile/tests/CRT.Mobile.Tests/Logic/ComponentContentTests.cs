using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Logic;

// The desktop CRT's component popup rules, as this app mirrors them (ComponentContent).
public sealed class ComponentContentTests
{
    private static ComponentImageRow Baseline(string pin, string reading) =>
        new() { BoardLabel = "U8", Pin = pin, ExpectedOscilloscopeReading = reading, File = $"{pin}.png" };

    [Fact]
    public void Pins_go_by_number_then_by_name_with_a_blank_last()
    {
        Assert.Equal(["2", "10", "A1", "b2", ""], new[] { "", "b2", "10", "A1", "2" }.Order(ComponentContent.PinOrder));
    }

    [Theory]
    [InlineData("2", 2)]
    [InlineData(" 2 [64K]", 2)]
    [InlineData("12V", null)]
    [InlineData("1A", null)]
    [InlineData("A1", null)]
    [InlineData("", null)]
    public void A_pins_number_is_the_digits_it_starts_with_unless_a_letter_runs_on(string pin, int? number)
    {
        Assert.Equal(number, ComponentContent.PinNumberOf(pin));
    }

    [Fact]
    public void Two_texts_are_one_pin_by_their_words_or_their_number()
    {
        Assert.True(ComponentContent.IsSamePin("2", "2 [64K]"));
        Assert.True(ComponentContent.IsSamePin("vcc", "VCC"));
        Assert.False(ComponentContent.IsSamePin("1A", "1"));
        Assert.False(ComponentContent.IsSamePin("", ""));
    }

    [Fact]
    public void One_reading_is_the_reading_and_readings_that_differ_each_say_their_pin()
    {
        Assert.Equal("HIGH", ComponentContent.ReadingOf([Baseline("2", "HIGH"), Baseline("2", "high")], "2"));
        Assert.Equal(
            "HIGH\nPulsing [64K]",
            ComponentContent.ReadingOf([Baseline("2", "HIGH"), Baseline("2 [64K]", "Pulsing"), Baseline("3", "LOW")], "2"));
        Assert.Equal(string.Empty, ComponentContent.ReadingOf([Baseline("3", "LOW")], "2"));
    }

    [Fact]
    public void A_reading_the_plain_pin_gives_too_says_no_pin_and_one_of_several_pins_says_each()
    {
        Assert.Equal(
            "HIGH\nPulsing",
            ComponentContent.ReadingOf([Baseline("2", "HIGH"), Baseline("2 [64K]", "Pulsing"), Baseline("2", "Pulsing")], "2"));
        Assert.Equal(
            "HIGH\nPulsing [64K] [256K]",
            ComponentContent.ReadingOf([Baseline("2", "HIGH"), Baseline("2 [64K]", "Pulsing"), Baseline("2 [256K]", "pulsing"), Baseline("2 [64k]", "Pulsing")], "2"));

        // A pin named, not numbered, has nothing beside a number to say.
        Assert.Equal("HIGH\nLOW", ComponentContent.ReadingOf([Baseline("VCC", "HIGH"), Baseline("vcc", "LOW")], "VCC"));
    }

    [Fact]
    public void A_row_is_the_components_in_any_capitals_and_in_the_region_or_every_region()
    {
        Assert.True(ComponentContent.InScope(" u7 ", "", "U7", "PAL"));
        Assert.True(ComponentContent.InScope("U7", "pal", "U7", "PAL"));
        Assert.False(ComponentContent.InScope("U7", "NTSC", "U7", "PAL"));
        Assert.False(ComponentContent.InScope("U77", "", "U7", "PAL"));
        Assert.False(ComponentContent.InScope("", "", " ", "PAL"));
    }

    [Fact]
    public void A_board_comes_in_the_regions_it_lists_else_PAL_and_NTSC_when_a_row_says_either_else_none()
    {
        Assert.Equal(["PAL", "NTSC"], ComponentContent.RegionsOf(Fixtures.Board()));
        Assert.Equal(["Rev A", "Rev B"], ComponentContent.RegionsOf(new BoardFile { Regions = [" Rev A", "rev a", "Rev B", ""] }));
        Assert.Empty(ComponentContent.RegionsOf(new BoardFile { Components = [new ComponentRow { BoardLabel = "U1", Region = "Rev A" }] }));
    }

    [Fact]
    public void The_components_row_is_its_regions_else_the_one_for_every_region_else_the_first()
    {
        ComponentRow pal = new() { BoardLabel = "U1", Region = "PAL", TechnicalNameOrValue = "pal" };
        ComponentRow every = new() { BoardLabel = "U1", Region = "", TechnicalNameOrValue = "every" };
        ComponentRow ntsc = new() { BoardLabel = "U1", Region = "NTSC", TechnicalNameOrValue = "ntsc" };

        Assert.Equal("pal", ComponentContent.RowOf(new BoardFile { Components = [ntsc, every, pal] }, "u1", "PAL")?.TechnicalNameOrValue);
        Assert.Equal("every", ComponentContent.RowOf(new BoardFile { Components = [ntsc, every] }, "U1", "PAL")?.TechnicalNameOrValue);
        Assert.Equal("ntsc", ComponentContent.RowOf(new BoardFile { Components = [ntsc] }, "U1", "PAL")?.TechnicalNameOrValue);
        Assert.Null(ComponentContent.RowOf(new BoardFile(), "U1", "PAL"));
    }

    [Fact]
    public void The_title_and_category_line_leave_out_what_is_blank()
    {
        var row = new ComponentRow { FriendlyName = " ", TechnicalNameOrValue = "6510", Category = "IC", Package = "DIP-40" };

        Assert.Equal("U7 | 6510", ComponentContent.TitleOf("U7", row));
        Assert.Equal("IC | DIP-40", ComponentContent.CategoryLine(row));
        Assert.Equal("U7", ComponentContent.TitleOf("U7", null));
        Assert.Equal(string.Empty, ComponentContent.CategoryLine(null));
    }

    [Fact]
    public void Images_are_the_pictures_then_the_baselines_of_the_region_that_have_a_file()
    {
        List<ComponentImageRow> images = ComponentContent.ImagesOf(Fixtures.Board(), "U7", "PAL");

        Assert.Equal(["Pinout", "Pin 2", "Pin 40"], images.Select(ComponentContent.ImageLabel));
    }

    [Fact]
    public void The_pins_are_the_boards_and_those_only_a_baseline_names_each_with_its_first_baseline()
    {
        BoardFile board = Fixtures.Board();
        List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");

        Assert.Equal(
            [
                new PinLine("1", "VCC", "Power", "", -1),
                new PinLine("2", "A0", "Output", "Pulsing", 1),
                new PinLine("10", "A9", "Output", "", -1),
                new PinLine("40", "RES", "", "HIGH", 2),
            ],
            ComponentContent.PinsOf(board, "U7", "PAL", images));
    }

    // *** PIN 2 WAS LISTED AFTER PIN 40 (2026-12-11). *** A pin only a baseline names, with what
    // the baseline says beside its number, sorted as a name, after every numbered pin. It keeps
    // its words and sorts by its number.
    [Fact]
    public void A_pin_only_a_baseline_names_sorts_by_its_number()
    {
        BoardFile board = Fixtures.Board();
        board.ComponentPins.Clear();
        board.ScopeBaselines[0].Pin = "2 [64K]";
        List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");

        Assert.Equal(["2 [64K]", "40"], ComponentContent.PinsOf(board, "U7", "PAL", images).Select(pin => pin.Pin));
    }

    [Fact]
    public void How_the_baselines_were_measured_is_the_boards_scope_measurements_files()
    {
        Assert.Equal(["How the baselines were measured"], ComponentContent.MeasuringNotesOf(Fixtures.Board(), "PAL").Select(n => n.Name));
    }
}
