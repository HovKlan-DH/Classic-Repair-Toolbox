using Handlers.Collections;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Collections;

// ###########################################################################################
// A capture as a collection keeps it (CollectionCaptures): the pin shown, the settings read back from the oscilloscope in a
// baseline's words, and what the component info window showed of its component (owner request, 2026-11-27).
// ###########################################################################################
public sealed class CollectionCapturesTests
{
    private static readonly DateTimeOffset Now = new(2026, 11, 26, 12, 0, 0, TimeSpan.Zero);

    private static ComponentImageEntry Baseline(string pin = "12", string name = "/RAS") => new()
    {
        BoardLabel = " U7 ",
        Pin = pin,
        Name = name,
        ExpectedOscilloscopeReading = "Pulsing",
        File = "Scope baseline/U7_12_RAS.png",
        TimeDiv = "100us",
        VoltsDiv = "2V",
        TriggerLevelVolts = "1.5V"
    };

    private static readonly CollectionComponent Vic = new("U7", "U7 | VIC-II | 6569", null, null, null, null);

    [Fact]
    public void A_capture_keeps_its_pin_the_settings_read_back_and_its_component()
    {
        LocalCapture capture = CollectionCaptures.CaptureOf(Baseline(), new ScopeSettingsReading(50e-6, 2, 1.4), Vic, " Rigol DS1054Z ", Now);

        Assert.Equal(("U7", "12", "/RAS", "Pulsing"), (capture.ComponentLabel, capture.Pin, capture.SignalName, capture.ExpectedReading));
        Assert.Equal(("50us", "2V", "1.4V"), (capture.TimePerDivision, capture.VoltsPerDivision, capture.TriggerLevel));
        Assert.Same(Vic, capture.Component);
        Assert.Equal("Rigol DS1054Z", capture.Oscilloscope);
        Assert.Equal(Now, capture.CapturedUtc);
    }

    // The oscilloscope's model cannot ask, or it did not answer: the value is left out, never guessed.
    [Fact]
    public void A_setting_not_read_back_is_left_out()
    {
        LocalCapture capture = CollectionCaptures.CaptureOf(Baseline(), new ScopeSettingsReading(null, 9.9e37, null), null, null, Now);

        Assert.Null(capture.TimePerDivision);
        Assert.Null(capture.VoltsPerDivision);
        Assert.Null(capture.TriggerLevel);
        Assert.Null(capture.Oscilloscope);
        Assert.Null(CollectionCaptures.CaptureOf(Baseline(), null, null, null, Now).TimePerDivision);
    }

    // A component's picture (no pin) shown as the capture was taken is of no pin - and its name is no signal, nor has it a
    // reading (2026-11-29: the owner's captures over the "Pinout" picture read "U21 - Pinout").
    [Fact]
    public void A_capture_taken_over_a_picture_is_of_no_pin_signal_or_reading()
    {
        LocalCapture capture = CollectionCaptures.CaptureOf(Baseline(pin: string.Empty, name: "Pinout"), null, null, null, Now);

        Assert.Equal((null, null, null), (capture.Pin, capture.SignalName, capture.ExpectedReading));
    }

    // ---- The pin typed in the collection window (owner request, 2026-11-29: "make that pin number editable") ------------

    private static readonly CollectionComponent VicWithPins = new(
        "U7", "U7 | VIC-II | 6569", null, null, null,
        [new CollectionPin("12", "/RAS", "Output", "RAS", "Pulsing"), new CollectionPin("11", "AEC", "Output", null, "High\nLow [64K]"), new CollectionPin("7", null, "Input", null, null)]);

    // A pin typed takes its signal and reading from what the component's pin list said of it as it was captured.
    [Fact]
    public void A_pin_typed_takes_its_signal_and_reading_from_the_component_s_pins()
    {
        LocalCapture overPicture = CollectionCaptures.CaptureOf(Baseline(pin: string.Empty), null, VicWithPins, null, Now);

        LocalCapture typed = CollectionCaptures.WithPin(overPicture, " 12 ");

        Assert.Equal(("12", "/RAS", "Pulsing"), (typed.Pin, typed.SignalName, typed.ExpectedReading));
    }

    // Another pin of a baseline's capture: what belonged to the old pin goes - a pin the list does not name, or names without a
    // signal, has none; readings that differ (several lines) are no one reading.
    [Fact]
    public void Another_pin_lets_go_of_the_old_pin_s_signal_and_reading()
    {
        LocalCapture capture = CollectionCaptures.CaptureOf(Baseline(), null, VicWithPins, null, Now);

        Assert.Equal(("11", "AEC", (string?)null), Fields(CollectionCaptures.WithPin(capture, "11")));
        Assert.Equal(("7", (string?)null, (string?)null), Fields(CollectionCaptures.WithPin(capture, "7")));
        Assert.Equal(("40", (string?)null, (string?)null), Fields(CollectionCaptures.WithPin(capture, "40")));
        Assert.Equal(((string?)null, (string?)null, (string?)null), Fields(CollectionCaptures.WithPin(capture, "  ")));

        // No component told of: the pin alone.
        Assert.Equal(("13", (string?)null, (string?)null), Fields(CollectionCaptures.WithPin(capture with { Component = null }, "13")));

        static (string?, string?, string?) Fields(LocalCapture changed) => (changed.Pin, changed.SignalName, changed.ExpectedReading);
    }

    // The same pin, however it is typed, changes nothing - a baseline's own signal name stays.
    [Fact]
    public void The_same_pin_again_changes_nothing()
    {
        LocalCapture capture = CollectionCaptures.CaptureOf(Baseline(pin: "1A"), null, VicWithPins, null, Now);

        Assert.Same(capture, CollectionCaptures.WithPin(capture, " 1a "));
    }

    // A headline is one line, trimmed, at most what the server takes; nothing typed is none.
    [Fact]
    public void A_headline_typed_is_one_line_at_most_its_length()
    {
        Assert.Equal("Stays low after reset", CollectionCaptures.HeadlineOf(" Stays low\r\nafter reset "));
        Assert.Equal("Stays low after", CollectionCaptures.HeadlineOf("Stays low\nafter"));
        Assert.Null(CollectionCaptures.HeadlineOf("   "));
        Assert.Equal(CollectionRules.MaximumHeadlineLength, CollectionCaptures.HeadlineOf(new string('H', 500))!.Length);
    }

    // The oscilloscope as the "Oscilloscope" tab lists it - vendor and model, a "|" between them, its vendor said once (owner
    // requests, 2026-11-28: "the oscilloscope brand and model should be shown"; 2026-11-29: "Oscilloscope: <b>Rigol</b> |
    // <b>DS2202A</b>").
    [Theory]
    [InlineData("Rigol", "DS2202A", "Rigol | DS2202A")]
    [InlineData("Rigol", "Rigol DS1054Z", "Rigol | DS1054Z")]
    [InlineData("Siglent", "siglent SDS1104X-E", "Siglent | SDS1104X-E")]
    [InlineData("Rigol", "Rigol", "Rigol")]
    [InlineData("Rigol", " rigol ", "Rigol")]
    [InlineData("Pico", "PicoScope 2204A", "Pico | PicoScope 2204A")]
    [InlineData("Rigol", "Rigol-DS2202A", "Rigol | DS2202A")]
    [InlineData(" ", "DS1054Z", "DS1054Z")]
    [InlineData("Rigol", null, "Rigol")]
    [InlineData(null, " ", null)]
    public void The_oscilloscope_is_named_by_its_vendor_and_model(string? vendor, string? model, string? name) =>
        Assert.Equal(name, CollectionCaptures.OscilloscopeNameOf(vendor, model));

    // The window's facts and pin list as they are shown - blank fields as none, the purpose as its words, the pins listed.
    [Fact]
    public void A_component_is_told_as_the_window_shows_it()
    {
        CollectionComponent? component = CollectionCaptures.ComponentOf(
            " U7 ",
            "U7 | VIC-II | 6569",
            "IC | 6569 | DIP-40",
            "  ",
            "Makes **the** picture",
            [new ComponentPopupPin("12", "/RAS", "Output", "RAS", Reading: "Pulsing"), new ComponentPopupPin(" ", "x", "Input")]);

        Assert.NotNull(component);
        Assert.Equal(("U7", "U7 | VIC-II | 6569", "IC | 6569 | DIP-40", (string?)null, "Makes the picture"), (component.Label, component.Title, component.CategoryLine, component.Description, component.Purpose));
        Assert.Equal([new CollectionPin("12", "/RAS", "Output", "RAS", "Pulsing")], component.Pins);
    }

    // Nothing to tell is none; what passes the server's limits is cut, never refused.
    [Fact]
    public void A_component_with_nothing_to_tell_is_none_and_one_too_long_is_cut()
    {
        Assert.Null(CollectionCaptures.ComponentOf("U7", "", null, null, null, []));

        CollectionComponent long_ = CollectionCaptures.ComponentOf(
            "U7",
            new string('T', 500),
            null,
            null,
            null,
            Enumerable.Range(1, CollectionRules.MaximumPinsPerComponent + 5).Select(pin => new ComponentPopupPin($"{pin}", "n", "Input")))!;

        Assert.Equal(CollectionRules.MaximumComponentTextLength, long_.Title!.Length);
        Assert.Equal(CollectionRules.MaximumPinsPerComponent, long_.Pins!.Count);
        Assert.Empty(CollectionRules.ProblemsOf(
            new CollectionContentRequest("C64", "250407", null, null, null, null, Now.AddMonths(1), [new(new string('a', 64), "U7", "12", null, null, null, null, null, null, null)], [long_]),
            Now));
    }

    // ###########################################################################################
    // Owner request, 2026-11-29: "Also do show the other information in component info window, like files and links for the
    // component" - its replacement parts, its files by the checksum their bytes are stored under, and its links: a file under a
    // name of its own (one just picked in a draft) and a link that is no web address are left out, as the page could open
    // neither, and what is left is something the server takes.
    // ###########################################################################################
    [Fact]
    public void The_window_s_replacement_parts_files_and_links_go_along_when_the_page_could_open_them()
    {
        string sha = new('3', 64);
        string stored = Path.Combine(Path.GetTempPath(), "Data", "Files", "33", $"{sha}.pdf");

        CollectionComponent component = CollectionCaptures.ComponentOf(
            "U9",
            "U9 | Dynamic RAM | 4164",
            null,
            null,
            null,
            [],
            replacements: [new ComponentPopupReplacement("4164-15 - Drop-in replacement", "Any speed grade"), new ComponentPopupReplacement(" ", " ")],
            files: [("Datasheet", "Datasheets/4164.pdf", stored), ("Just picked", "Datasheets/new.pdf", Path.Combine(Path.GetTempPath(), "Datasheets", "new.pdf"))],
            links: [new ComponentLinkEntry { Name = "Explained", Url = " https://example.com/4164 " }, new ComponentLinkEntry { Name = "Old", Url = "ftp://example.com/4164" }])!;

        Assert.Equal([new CollectionReplacement("4164-15 - Drop-in replacement", "Any speed grade")], component.Replacements);
        Assert.Equal([new CollectionFile("Datasheet", "Datasheets/4164.pdf", sha)], component.Files);
        Assert.Equal([new CollectionLink("Explained", "https://example.com/4164")], component.Links);
        Assert.Empty(CollectionRules.ProblemsOf(
            new CollectionContentRequest("C64", "250407", null, null, null, null, Now.AddMonths(1), [new(new string('a', 64), "U9", "2", null, null, null, null, null, null, null)], [component]),
            Now));

        // A component with nothing but a link still has something to tell.
        Assert.NotNull(CollectionCaptures.ComponentOf("U9", null, null, null, null, [], links: [new ComponentLinkEntry { Name = "Explained", Url = "https://example.com/4164" }]));
    }

    // Code review, 2026-11-29: a link typed with no scheme is opened by CRT with https:// (LinkTarget), so the page gets it so -
    // left out, it was missing from the page while the window opened it. A mail address is no web address, and stays off it.
    [Fact]
    public void A_component_link_typed_without_its_scheme_is_sent_as_CRT_opens_it()
    {
        CollectionComponent component = CollectionCaptures.ComponentOf(
            "U9", null, null, null, null, [],
            links:
            [
                new ComponentLinkEntry { Name = "Forum", Url = " www.lemon64.com/forum/viewtopic.php?t=1 " },
                new ComponentLinkEntry { Name = "Mail", Url = "mailto:anna@example.org" }
            ])!;

        Assert.Equal([new CollectionLink("Forum", "https://www.lemon64.com/forum/viewtopic.php?t=1")], component.Links);
    }

    [Theory]
    [InlineData("3f7a000000000000000000000000000000000000000000000000000000000000.pdf", "3f7a000000000000000000000000000000000000000000000000000000000000")]
    [InlineData("3F7A000000000000000000000000000000000000000000000000000000000000.pdf", null)]
    [InlineData("4164.pdf", null)]
    [InlineData("", null)]
    public void A_file_s_checksum_is_read_off_where_its_bytes_are_stored(string name, string? sha) =>
        Assert.Equal(sha, CollectionCaptures.ShaOfStoredFile(name.Length == 0 ? name : Path.Combine(Path.GetTempPath(), "Files", "3f", name)));

    // ###########################################################################################
    // Owner request, 2026-11-29: "it works alike the application, where I both dynamically can choose a pin from the table or
    // the IC view" - where each pin is on the drawn pinout, as parts of the drawing, so the page lays them over its picture at
    // any size: cut to the drawing, each pin once, one of no size or past the pins a drawing has left out.
    // ###########################################################################################
    [Fact]
    public void A_pin_s_area_is_told_as_parts_of_the_drawing()
    {
        IReadOnlyList<CollectionPinArea> areas = CollectionCaptures.PinAreasOf(
            [
                (1, 0, 12, 55, 24),
                (16, 130, 12, 70, 24),       // past the right edge - cut to it
                (1, 0, 36, 55, 24),          // pin 1 again
                (2, 0, 36, 0, 24),           // no width
                (0, 0, 60, 55, 24),          // no such pin
                (3, -10, 84, 65, 24)         // past the left edge - cut to it
            ],
            width: 184,
            height: 268);

        Assert.Equal(
            [
                new CollectionPinArea(1, 0, 0.0448, 0.2989, 0.0896),
                new CollectionPinArea(16, 0.7065, 0.0448, 0.2935, 0.0896),
                new CollectionPinArea(3, 0, 0.3134, 0.2989, 0.0896)
            ],
            areas);

        Assert.Empty(CollectionCaptures.PinAreasOf([(1, 0, 0, 10, 10)], width: 0, height: 268));
    }

    // "Set view as thumbnail": the picture is drawn by that view, so its settings are the view's (owner decision, 2026-12-02, of a baseline).
    [Fact]
    public void A_view_set_as_a_capture_s_thumbnail_sets_its_settings_too()
    {
        var capture = new LocalCapture { ComponentLabel = "U7", TimePerDivision = "500us", VoltsPerDivision = "2V", TriggerLevel = "1V", Caption = "Odd" };

        LocalCapture viewed = CollectionCaptures.WithView(capture, "timeDiv=5E-06", new ScopeSettingsReading(5e-6, 1, 0.75));

        Assert.Equal(("timeDiv=5E-06", "5us", "1V", "0.75V", "Odd"), (viewed.RecordingView, viewed.TimePerDivision, viewed.VoltsPerDivision, viewed.TriggerLevel, viewed.Caption));
        Assert.Null(CollectionCaptures.WithView(viewed, string.Empty, new ScopeSettingsReading(5e-6, 1, 0.75)).RecordingView);
    }

    // Code review, 2026-11-29: an area only a sliver inside the drawing has a size before rounding and none after - sent so, the
    // server refused the whole share. It is left out as one of no size; a later area of the same pin is taken.
    [Fact]
    public void A_pin_s_area_that_rounds_to_no_size_is_left_out()
    {
        IReadOnlyList<CollectionPinArea> areas = CollectionCaptures.PinAreasOf(
            [
                (5, 183.999, 0, 10, 24),     // 0.001 px inside the right edge
                (6, 0, 0, 55, 0.001),        // 0.001 px high
                (5, 100, 0, 10, 24)
            ],
            width: 184,
            height: 268);

        Assert.Equal([new CollectionPinArea(5, 0.5435, 0, 0.0543, 0.0896)], areas);
        Assert.All(areas, area => Assert.True(area.Width > 0 && area.Height > 0));
    }
}
