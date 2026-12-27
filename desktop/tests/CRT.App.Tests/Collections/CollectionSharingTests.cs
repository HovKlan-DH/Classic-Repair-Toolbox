using Handlers.Collections;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Collections;

// ###########################################################################################
// A collection as it is shared (CollectionSharing): the request sent, the page's order, a change since it was shared, and
// what "Copy link" puts on the clipboard.
// ###########################################################################################
public sealed class CollectionSharingTests
{
    private static readonly DateTimeOffset Now = new(2026, 11, 26, 12, 0, 0, TimeSpan.Zero);

    private static LocalCapture Capture(string label, string? pin, int minute = 0, CollectionComponent? component = null) =>
        new()
        {
            Sha256 = new string((char)('a' + (label.Length + (pin?.Length ?? 0) + minute) % 6), 64),
            ComponentLabel = label,
            Pin = pin,
            SignalName = "/RAS",
            TimePerDivision = "50us",
            Component = component,
            CapturedUtc = Now.AddMinutes(minute)
        };

    private static LocalCollection Collection(params LocalCapture[] captures) =>
        new()
        {
            LocalId = new string('0', 32),
            HardwareName = "Commodore 64",
            BoardName = "250407",
            Region = "PAL",
            Title = "No picture",
            CreatedUtc = Now,
            Captures = captures
        };

    [Fact]
    public void Captures_are_shown_by_component_then_pin_then_as_taken()
    {
        IReadOnlyList<LocalCapture> ordered = CollectionSharing.InPageOrder(
        [
            Capture("U10", "1"),
            Capture("U2", "12", minute: 5),
            Capture("U2", "2"),
            Capture("U2", "12", minute: 1)
        ]);

        Assert.Equal(
            ["U2 2", "U2 12 1", "U2 12 5", "U10 1"],
            ordered.Select(capture => $"{capture.ComponentLabel} {capture.Pin}" + (capture.Pin == "12" ? $" {capture.CapturedUtc.Minute}" : string.Empty)));
    }

    // The oscilloscopes the captures were taken with, each once as first taken (owner request, 2026-11-28) - none known, none sent,
    // so a collection shared before CRT kept them reads as unchanged.
    [Fact]
    public void The_request_names_each_oscilloscope_once_as_first_taken()
    {
        CollectionContentRequest request = CollectionSharing.RequestOf(
            Collection(
                Capture("U2", "1", minute: 3) with { Oscilloscope = "Siglent SDS1104X-E" },
                Capture("U1", "1", minute: 1) with { Oscilloscope = "Rigol DS1054Z" },
                Capture("U3", "1", minute: 5) with { Oscilloscope = "rigol ds1054z" },
                Capture("U4", "1", minute: 7)),
            Now.AddYears(1));

        Assert.Equal(["Rigol DS1054Z", "Siglent SDS1104X-E"], request.Oscilloscopes);
        Assert.Null(CollectionSharing.RequestOf(Collection(Capture("U1", "1")), Now.AddYears(1)).Oscilloscopes);
    }

    // Owner request, 2026-11-30: 'for the "Internet posts" it should be optional, if the user wants this listed or not when
    // sharing' - unchecked, the request lists none (and the page shows none); a collection kept before the choice existed has no
    // field for it, reads as listing them, and so shares exactly what it did - no change since it was shared.
    [Fact]
    public void The_internet_posts_are_sent_only_while_they_are_to_be_shown()
    {
        LocalCollection collection = Collection(Capture("U1", "1")) with { ForumLinks = ["https://www.lemon64.com/forum/viewtopic.php?t=1"] };

        Assert.Equal(["https://www.lemon64.com/forum/viewtopic.php?t=1"], CollectionSharing.RequestOf(collection, Now.AddYears(1)).ForumLinks);
        Assert.Empty(CollectionSharing.RequestOf(collection with { ListPostsOnPage = false }, Now.AddYears(1)).ForumLinks!);

        string kept = System.Text.Json.JsonSerializer.Serialize(collection).Replace(",\"listPostsOnPage\":true", string.Empty, StringComparison.Ordinal);

        Assert.DoesNotContain("listPostsOnPage", kept, StringComparison.Ordinal);
        Assert.True(System.Text.Json.JsonSerializer.Deserialize<LocalCollection>(kept)!.ListPostsOnPage);
    }

    // Code review, 2026-11-29: a capture kept before 2026-11-29 names its oscilloscope "Rigol DS2202A", one since "Rigol | DS2202A"
    // - the same one, named once, by the "|" spelling the page shows each part bold.
    [Fact]
    public void An_oscilloscope_named_with_and_without_its_bar_is_named_once()
    {
        CollectionContentRequest request = CollectionSharing.RequestOf(
            Collection(
                Capture("U1", "1", minute: 1) with { Oscilloscope = "Rigol DS2202A" },
                Capture("U2", "1", minute: 3) with { Oscilloscope = "Rigol | DS2202A" },
                Capture("U3", "1", minute: 5) with { Oscilloscope = "Siglent | SDS1104X-E" }),
            Now.AddYears(1));

        Assert.Equal(["Rigol | DS2202A", "Siglent | SDS1104X-E"], request.Oscilloscopes);

        // A model whose name ran into its vendor's was kept whole before (code review, 2026-11-29): the same one too.
        CollectionContentRequest ranTogether = CollectionSharing.RequestOf(
            Collection(
                Capture("U1", "1", minute: 1) with { Oscilloscope = "PicoScope 2204A" },
                Capture("U2", "1", minute: 2) with { Oscilloscope = "Pico | PicoScope 2204A" },
                Capture("U3", "1", minute: 3) with { Oscilloscope = "Rigol-DS1054Z" },
                Capture("U4", "1", minute: 4) with { Oscilloscope = "Rigol | DS1054Z" }),
            Now.AddYears(1));

        Assert.Equal(["Pico | PicoScope 2204A", "Rigol | DS1054Z"], ranTogether.Oscilloscopes);
    }

    // ###########################################################################################
    // Code review, 2026-11-29: a capture kept from before a rule came never holds the collection back for good - a place the
    // server refuses (a sliver rounded to nothing, kept before today's fix) takes the places off, and files past the collection's
    // limit are left off the page; the same bytes again are no other file.
    // ###########################################################################################
    [Fact]
    public void What_the_server_would_refuse_of_older_captures_is_left_off_the_share()
    {
        CollectionComponent sliver = new("U7", "U7", null, null, null, null, PinoutAreas: [new CollectionPinArea(1, 0, 0.1, 0.3, 0.05), new CollectionPinArea(2, 0.99, 0.1, 0, 0.05)]);

        CollectionContentRequest request = CollectionSharing.RequestOf(Collection(Capture("U7", "1", component: sliver) with { PinoutSha256 = new string('d', 64) }), Now.AddYears(1));

        Assert.Null(request.Components!.Single().PinoutAreas);
        Assert.Empty(CollectionRules.ProblemsOf(request, Now));

        static string Hex(int n) => n.ToString("x64", System.Globalization.CultureInfo.InvariantCulture);

        CollectionComponent Listing(string label, int from) =>
            new(label, label, null, null, null, null, Files: Enumerable.Range(from, 50).Select(n => new CollectionFile($"File {n}", "x.pdf", Hex(n))).ToList());

        LocalCapture[] captures = Enumerable.Range(0, 7)
            .Select(c => Capture($"U{c + 1}", "1", minute: c, component: Listing($"U{c + 1}", c == 6 ? 0 : c * 50)) with { Sha256 = Hex(1000 + c) })
            .Append(Capture("U8", "1", minute: 8, component: Listing("U8", 300)) with { Sha256 = Hex(2000) })
            .ToArray();

        CollectionContentRequest many = CollectionSharing.RequestOf(Collection(captures), Now.AddYears(1));
        IReadOnlyList<CollectionComponent> sent = many.Components!;

        // U1..U6 list 300 different files, U7 the same as U1, U8 50 more: those are left off.
        Assert.Equal(CollectionRules.MaximumFilesPerCollection, sent.SelectMany(component => component.Files ?? []).Select(file => file.Sha256).Distinct().Count());
        Assert.Equal(50, sent.Single(component => component.Label == "U7").Files!.Count);
        Assert.Null(sent.Single(component => component.Label == "U8").Files);
        Assert.Empty(CollectionRules.ProblemsOf(many, Now));
    }

    // ###########################################################################################
    // Code review, 2026-11-29: the page lays a component's places over every capture's OWN pinout picture, and the component is
    // told as its latest capture saw it - so the places go only when every capture of it with a picture was measured on the same
    // drawing (a hair of rounding aside), else the pictures go alone. A capture with no picture says nothing of it.
    // ###########################################################################################
    [Fact]
    public void A_component_s_places_on_its_drawing_go_only_when_every_picture_of_it_has_them()
    {
        CollectionComponent Measured(params CollectionPinArea[] areas) =>
            new("U7", "U7 | VIC-II | 6569", null, null, null, null, PinoutAreas: areas.Length == 0 ? null : areas);

        CollectionPinArea pin1 = new(1, 0, 0.1, 0.3, 0.05), pin2 = new(2, 0, 0.15, 0.3, 0.05);
        string pinout = new('d', 64);

        CollectionComponent? Sent(params LocalCapture[] captures) =>
            CollectionSharing.RequestOf(Collection(captures), Now.AddYears(1)).Components?.Single();

        // The same drawing at another size, rounded otherwise: the same places.
        CollectionComponent? same = Sent(
            Capture("U7", "1", minute: 1, Measured(pin1 with { X = 0.0001 }, pin2)) with { PinoutSha256 = pinout },
            Capture("U7", "2", minute: 2, Measured(pin1, pin2)) with { PinoutSha256 = new string('e', 64) },
            Capture("U7", "3", minute: 0, Measured()));

        Assert.Equal([pin1, pin2], same!.PinoutAreas);

        // A picture from before CRT sent the places, or of a drawing laid out otherwise: none at all.
        Assert.Null(Sent(
            Capture("U7", "1", minute: 1, Measured()) with { PinoutSha256 = pinout },
            Capture("U7", "2", minute: 2, Measured(pin1, pin2)) with { PinoutSha256 = new string('e', 64) })!.PinoutAreas);
        Assert.Null(Sent(
            Capture("U7", "1", minute: 1, Measured(pin1)) with { PinoutSha256 = pinout },
            Capture("U7", "2", minute: 2, Measured(pin1, pin2)) with { PinoutSha256 = new string('e', 64) })!.PinoutAreas);
        Assert.Null(Sent(
            Capture("U7", "1", minute: 1) with { PinoutSha256 = pinout },
            Capture("U7", "2", minute: 2, Measured(pin1, pin2)) with { PinoutSha256 = new string('e', 64) })!.PinoutAreas);
    }

    [Fact]
    public void The_request_carries_every_capture_in_the_page_s_order_and_its_pinout_drawing()
    {
        CollectionContentRequest request = CollectionSharing.RequestOf(
            Collection(Capture("U8", "1"), Capture("U7", "12") with { PinoutSha256 = new string('d', 64) }),
            Now.AddYears(1));

        Assert.Equal(("Commodore 64", "250407", "PAL", "No picture"), (request.HardwareName, request.BoardName, request.Region, request.Title));
        Assert.Equal(Now.AddYears(1), request.DeleteAtUtc);
        Assert.Equal(["U7", "U8"], request.Images.Select(image => image.ComponentLabel));
        Assert.Equal(new string('d', 64), request.Images[0].PinoutSha256);
        Assert.Null(request.Images[1].PinoutSha256);
        Assert.Null(request.Components);
    }

    // Each component captured once, as its LATEST capture told of it - named as its captures name it, in the page's order.
    [Fact]
    public void The_request_tells_of_each_component_once_as_last_captured()
    {
        CollectionComponent before = new("U7", "U7 | old", null, null, null, null);
        CollectionComponent after = new("U7", "U7 | VIC-II", null, null, null, null);
        CollectionComponent cpu = new("u2", "U2 | CPU", null, null, null, null);

        CollectionContentRequest request = CollectionSharing.RequestOf(
            Collection(Capture("U7", "12", minute: 1, component: before), Capture("U7", "13", minute: 9, component: after), Capture("U2", "1", component: cpu), Capture("U8", "1")),
            Now.AddYears(1));

        Assert.Equal([("U2", "U2 | CPU"), ("U7", "U7 | VIC-II")], request.Components!.Select(component => (component.Label, component.Title)));
    }

    // Owner decision, 2026-11-27: "every time the user shares it again, it resets its time" - counted from every share, whatever
    // the last share sent - and gone once its last day has ended (owner request, 2026-11-29: "if the deletion date says
    // 2026-Nov-20, then it should be deleted at earliest at 2026-Nov-21").
    [Fact]
    public void The_deletion_date_is_the_choice_counted_from_the_share_to_the_end_of_its_last_day()
    {
        LocalCollection collection = Collection() with { Lifetime = "1w" };
        DateTimeOffset weekOn = new(2026, 12, 4, 0, 0, 0, TimeSpan.Zero);
        DateTimeOffset yearOn = new(2027, 11, 27, 0, 0, 0, TimeSpan.Zero);

        Assert.Equal(weekOn, CollectionSharing.DeleteAtFor(collection, Now));
        Assert.Equal(weekOn, CollectionSharing.DeleteAtFor(collection with { DeleteAtUtc = Now.AddMonths(1) }, Now));
        Assert.Equal(yearOn, CollectionSharing.DeleteAtFor(collection with { Lifetime = "5y" }, Now));

        // "6 months" is no choice since 2026-11-28 (owner request: "1 day, 1 week, 1 month, 1 year") - kept, it reads as a year.
        Assert.Equal(yearOn, CollectionSharing.DeleteAtFor(collection with { Lifetime = "6m" }, Now));
    }

    // A capture's own headline goes with it (owner request, 2026-11-29), and a headline typed since it was shared is a change.
    [Fact]
    public void A_capture_s_headline_is_sent_and_a_new_one_is_a_change()
    {
        LocalCollection collection = Collection(Capture("U7", "12") with { Headline = "Stays low" }) with
        {
            OwnerKey = new string('c', CollectionRules.OwnerKeyLength),
            ServerId = "k7mq3x9vbn2p",
            DeleteAtUtc = Now.AddYears(1)
        };

        CollectionContentRequest request = CollectionSharing.RequestOf(collection, Now.AddYears(1));

        Assert.Equal("Stays low", request.Images[0].Headline);

        LocalCollection shared = collection with { SharedContentHash = CollectionSharing.ContentHash(request) };

        Assert.False(CollectionSharing.HasChangesNotShared(shared));
        Assert.True(CollectionSharing.HasChangesNotShared(shared with { Captures = [shared.Captures[0] with { Headline = "Pulses" }] }));
        Assert.True(CollectionSharing.HasChangesNotShared(shared with { Captures = [shared.Captures[0] with { Pin = "13" }] }));
    }

    // Owner request, 2026-11-29: "do bold the values for "T/DIV" + "V/DIV" + "Trigger level"" - and what it should read, on the
    // same line; one not read back says so, plain.
    [Fact]
    public void A_capture_s_settings_are_listed_with_their_values_bold()
    {
        Assert.Equal(
            "T/DIV <b>50µs</b> | V/DIV not read | Trigger level <b>1V</b> | Expected reading: <b>Pulsing</b>",
            CollectionSharing.SettingsMarked(Capture("U7", "12") with { TriggerLevel = "1V", ExpectedReading = "Pulsing" }));

        Assert.Equal("T/DIV <b>50µs</b> | V/DIV not read | Trigger level not read", CollectionSharing.SettingsMarked(Capture("U7", "12")));
    }

    // As its page names it under the capture seen large: "Component: " and the parts of CRT's title, each bold - its label alone
    // for a capture taken before CRT kept its component's facts.
    [Fact]
    public void A_capture_s_component_is_named_as_its_page_names_it()
    {
        Assert.Equal(
            "Component: <b>U21</b> | <b>VIC-II</b> | <b>8566</b>",
            CollectionSharing.ComponentLineOf(Capture("U21", "12", component: new CollectionComponent("U21", "U21 | VIC-II | 8566", null, null, null, null))));

        Assert.Equal("Component: <b>U21</b>", CollectionSharing.ComponentLineOf(Capture(" U21 ", "12")));
    }

    [Fact]
    public void A_change_since_it_was_shared_is_known_by_what_was_sent()
    {
        LocalCollection collection = Collection(Capture("U7", "12")) with
        {
            OwnerKey = new string('c', CollectionRules.OwnerKeyLength),
            ServerId = "k7mq3x9vbn2p",
            DeleteAtUtc = Now.AddYears(1)
        };

        string sent = CollectionSharing.ContentHash(CollectionSharing.RequestOf(collection, Now.AddYears(1)));
        LocalCollection shared = collection with { SharedContentHash = sent };

        Assert.False(CollectionSharing.HasChangesNotShared(shared));
        Assert.True(CollectionSharing.HasChangesNotShared(shared with { Description = "Found the bad trace" }));
        Assert.True(CollectionSharing.HasChangesNotShared(shared with { DeleteAtUtc = Now.AddYears(5) }));

        // Never shared: nothing to send a change to - nor shared with an account before 2026-11-28, which no key here owns.
        Assert.False(CollectionSharing.HasChangesNotShared(shared with { ServerId = null, Description = "x" }));
        Assert.False(CollectionSharing.HasChangesNotShared(shared with { OwnerKey = null, Description = "x" }));
    }

    // The link and a line saying what it is, in each format (owner decision, 2026-11-28) - each capture's own link went with the
    // "Looks wrong" mark (owner request, 2026-11-27). The line names no CRT (owner request, 2026-11-29: ", shared with Classic
    // Repair Toolbox" - "this sounds like advertising, and I do not like that").
    [Fact]
    public void Copy_link_is_the_link_and_its_line_in_each_format()
    {
        LocalCollection shared = Collection(Capture("U7", "12"), Capture("U8", "1")) with
        {
            PageUrl = "https://classic-repair-toolbox.dk/collections/k7mq3x9vbn2p"
        };

        Assert.Equal(
            "[url=https://classic-repair-toolbox.dk/collections/k7mq3x9vbn2p]No picture[/url] - 2 oscilloscope captures of Commodore 64 250407 (PAL)",
            CollectionSharing.ForumText(shared, CollectionLinkFormat.BbCode));

        Assert.Equal(
            "[No picture](https://classic-repair-toolbox.dk/collections/k7mq3x9vbn2p) - 2 oscilloscope captures of Commodore 64 250407 (PAL)",
            CollectionSharing.ForumText(shared, CollectionLinkFormat.Markdown));

        Assert.Equal(
            "No picture - 2 oscilloscope captures of Commodore 64 250407 (PAL): https://classic-repair-toolbox.dk/collections/k7mq3x9vbn2p",
            CollectionSharing.ForumText(shared, CollectionLinkFormat.Plain));

        Assert.Equal(
            "<a href=\"https://classic-repair-toolbox.dk/collections/k7mq3x9vbn2p\">No picture</a> - 2 oscilloscope captures of Commodore 64 250407 (PAL)",
            CollectionSharing.ForumText(shared, CollectionLinkFormat.Html));

        // The line after an HTML link is HTML too.
        Assert.EndsWith(
            "of Amstrad &amp; Schneider CPC 664 (PAL)",
            CollectionSharing.ForumText(shared with { HardwareName = "Amstrad & Schneider", BoardName = "CPC 664" }, CollectionLinkFormat.Html),
            StringComparison.Ordinal);

        foreach (CollectionLinkFormat format in CollectionLinkFormats.All)
            Assert.DoesNotContain("Classic Repair Toolbox", CollectionSharing.ForumText(shared, format), StringComparison.Ordinal);
    }

    // A capture copied into a worklog as a photo (owner decision, 2026-11-27: "A copy of its captures") says where it was taken,
    // the settings, what it should read and its note - the values bold, as a note with formatting.
    [Fact]
    public void A_capture_s_worklog_comment_says_its_place_settings_reading_and_note()
    {
        LocalCapture capture = Capture("U7", "12") with
        {
            VoltsPerDivision = "2V",
            ExpectedReading = "Pulsing",
            Caption = "Stays low\nafter reset"
        };

        string comment = CollectionSharing.WorklogCommentOf(capture);

        Assert.Equal(
            "**U7, pin 12** - /RAS\n" +
            "This capture: T/DIV **50µs** | V/DIV **2V** | Trigger level not read\n" +
            "Expected reading: **Pulsing**\n" +
            "Stays low\nafter reset",
            comment);
        Assert.Equal(
            "U7, pin 12 - /RAS\nThis capture: T/DIV 50µs | V/DIV 2V | Trigger level not read\nExpected reading: Pulsing\nStays low\nafter reset",
            RichNote.PlainOf(comment));
    }

    // Its own headline first, bold, as its page heads it (owner request, 2026-11-29).
    [Fact]
    public void A_capture_s_worklog_comment_starts_with_its_headline() =>
        Assert.StartsWith("**Stays low**\n**U7, pin 12** - /RAS\n", CollectionSharing.WorklogCommentOf(Capture("U7", "12") with { Headline = " Stays low " }), StringComparison.Ordinal);

    // A deep capture goes with its recording and the view its page draws it by - and a picture of a screen with neither.
    [Fact]
    public void A_deep_capture_is_shared_with_its_recording_and_its_view()
    {
        LocalCapture deep = Capture("U7", "12") with { RecordingSha256 = new string('9', 64), RecordingView = "timeDiv=1E-06; voltsDiv=1; offset=0; moment=0" };

        CollectionImageEntry entry = CollectionSharing.EntryOf(deep);

        Assert.Equal((deep.RecordingSha256, deep.RecordingView), (entry.RecordingSha256, entry.RecordingView));

        CollectionImageEntry screen = CollectionSharing.EntryOf(deep with { RecordingSha256 = null });
        Assert.Equal((null, null), (screen.RecordingSha256, screen.RecordingView));

        // Another view is a change its page has not got yet.
        LocalCollection collection = Collection(deep) with { ServerId = "k7mq3x9vbn2p", OwnerKey = new string('c', 64), DeleteAtUtc = Now.AddYears(1) };
        LocalCollection shared = collection with { SharedContentHash = CollectionSharing.ContentHash(CollectionSharing.RequestOf(collection, Now.AddYears(1))) };

        Assert.False(CollectionSharing.HasChangesNotShared(shared));
        Assert.True(CollectionSharing.HasChangesNotShared(shared with { Captures = [deep with { RecordingView = null }] }));

        // Which picture its page shows for now is this computer's to remember, and no change of it.
        Assert.False(CollectionSharing.HasChangesNotShared(shared with { Captures = [deep with { PictureOnPage = new string('8', 64) }] }));
    }

    // A character the note format reads stays a character.
    [Fact]
    public void A_capture_s_worklog_comment_keeps_a_star_in_its_note_a_star()
    {
        string comment = CollectionSharing.WorklogCommentOf(Capture("U7", null) with { Caption = "*very* odd" });

        Assert.EndsWith("*very* odd", RichNote.PlainOf(comment), StringComparison.Ordinal);
        Assert.StartsWith("**U7** - /RAS\n", comment, StringComparison.Ordinal);
    }

    [Fact]
    public void A_collection_not_shared_has_nothing_to_copy() =>
        Assert.Equal(string.Empty, CollectionSharing.ForumText(Collection(Capture("U7", "12")), CollectionLinkFormat.BbCode));

    [Fact]
    public void A_collection_is_named_by_its_title_and_listed_with_its_count()
    {
        Assert.Equal("No picture (2 captures)", CollectionSharing.LineOf(Collection(Capture("U7", "1"), Capture("U7", "2"))));
        Assert.Equal("Untitled collection (1 capture)", CollectionSharing.LineOf(Collection(Capture("U7", "1")) with { Title = " " }));
        Assert.Equal("U7 captures, 2026-November-26", CollectionSharing.DefaultTitle("U7", Now));
    }
}
