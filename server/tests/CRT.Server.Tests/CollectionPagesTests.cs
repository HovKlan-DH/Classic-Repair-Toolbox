using System.Security.Cryptography;
using System.Text;
using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Collections;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // A shared collection's page (CollectionPages): it names nobody, says where it comes from and when it goes, shows each
    // capture with its settings and, seen large, what CRT's component info window said of its component, and carries nothing
    // anybody typed as markup.
    // ###########################################################################################
    public sealed class CollectionPagesTests
    {
        private static readonly DateTimeOffset Created = new(2026, 11, 26, 12, 0, 0, TimeSpan.Zero);

        private const string Site = "https://classic-repair-toolbox.dk";

        private static readonly string ShaA = new('a', 64);

        private static readonly string ShaB = new('b', 64);

        private static readonly string PinoutSha = new('d', 64);

        private static CollectionImageRecord Capture(string sha, string label, string pin, string? caption = null, string? pinout = null) =>
            new(new CollectionImageEntry(sha, label, pin, "/RAS", "Pulsing", "100us", "2V", "1V", caption, Created, pinout), 800, 480);

        private static CollectionRecord Collection(params CollectionImageRecord[] images) =>
            new("k7mq3x9vbn2p", new string('f', 64), "Commodore 64", "250407", "PAL", "No picture after changing the PLA", "It went black.\nThen it smelled.",
                ["https://www.lemon64.com/forum/viewtopic.php?t=1"], Created, Created, Created.AddYears(1), null, null, images, images.Length);

        private static string Page(CollectionRecord collection, CollectionPageView? view = null) =>
            CollectionPages.Page(Site, collection, view);

        [Fact]
        public void The_page_says_the_board_the_id_and_when_it_was_shared_and_goes()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.Contains("<h2 class=\"headline\">No picture after changing the PLA</h2>", html, StringComparison.Ordinal);
            Assert.Contains("<code>k7mq3x9vbn2p</code>", html, StringComparison.Ordinal);
            Assert.Contains("Shared 2026-November-26", html, StringComparison.Ordinal);
            Assert.Contains("<span class=\"badge-red\">Will be deleted <b>2027-November-26</b></span>", html, StringComparison.Ordinal);
        }

        // Owner requests, 2026-11-29: "remove this text - again, this is advertising: "Shared with Classic Repair Toolbox, which
        // helps hobbyists repair vintage computers. Download it - it is free."" - the footer keeps only the way to report the page;
        // and 2026-11-30: 'change this to "If there is something on this page that should not be here, then report it by a click
        // [Report content]"' - a form posting to this service, no mail address on the page any more.
        [Fact]
        public void The_footer_is_the_way_to_report_the_page_and_says_nothing_of_Classic_Repair_Toolbox()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));
            string footer = html[html.IndexOf("<footer>", StringComparison.Ordinal)..html.IndexOf("</footer>", StringComparison.Ordinal)];

            Assert.Equal(
                $"<footer><form class=\"report\" method=\"post\" action=\"{Site}/collections/k7mq3x9vbn2p/report\">" +
                "<p>If there is something on this page that should not be here, then report it by a click " +
                "<button type=\"submit\" class=\"report\">Report content</button></p></form>",
                footer);
            Assert.DoesNotContain("Classic Repair Toolbox", footer, StringComparison.Ordinal);
            Assert.DoesNotContain("mailto:", html, StringComparison.Ordinal);
        }

        // The other pages have nothing anybody put on them to report - and no mail address to harvest either.
        [Fact]
        public void Only_a_collection_s_own_page_has_a_footer()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "U7", "12"));

            foreach (string page in new[]
            {
                CollectionPages.NotFound(),
                CollectionPages.NotSetUp(),
                CollectionPages.Deleted(collection with { DeletedUtc = Created, DeletedReason = CollectionDeletedReasons.Administrator }),
                CollectionPages.SharingStopped(collection),
                CollectionPages.ListSignedOut(Site),
                CollectionPages.List(Site, Administrator, Token, [collection]),
                CollectionPages.Reported(Site, collection, toldAlready: false),
                CollectionPages.NothingBlocked(Site)
            })
            {
                Assert.DoesNotContain("<footer", page, StringComparison.Ordinal);
                Assert.DoesNotContain("mailto:", page, StringComparison.Ordinal);
            }
        }

        // What the reader is answered after "Report content": thanked - or told the administrator knows already, or why not - and
        // the way back to the page.
        [Fact]
        public void The_reader_is_answered_and_led_back_to_the_page()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "U7", "12"));
            string back = $"<p><a href=\"{Site}/collections/k7mq3x9vbn2p\">Back to the collection</a></p>";

            static string Encoded(string text) => System.Net.WebUtility.HtmlEncode(text);

            string reported = CollectionPages.Reported(Site, collection, toldAlready: false);
            Assert.Contains($"<h1>{CollectionPages.ReportedTitle}</h1><p class=\"lead\">{Encoded(CollectionPages.ReportedText)}</p>{back}", reported, StringComparison.Ordinal);

            Assert.Contains(Encoded(CollectionPages.ToldAlreadyText), CollectionPages.Reported(Site, collection, toldAlready: true), StringComparison.Ordinal);
            Assert.Contains($"{Encoded(CollectionPages.NoMoreReportsText)}</p>{back}", CollectionPages.NoMoreReports(Site, collection), StringComparison.Ordinal);
            Assert.Contains($"{Encoded(CollectionPages.ReportNotSentText)}</p>{back}", CollectionPages.ReportNotSent(Site, collection), StringComparison.Ordinal);
        }

        // "Do not allow it to be shared again" on a collection deleted already blocks nothing, and the administrator is told so in
        // words, with the way back to the list - never the list, as if it had been done (code review, 2026-12-07).
        [Fact]
        public void Deleting_for_good_what_was_deleted_already_is_said_with_the_way_back_to_the_list()
        {
            string html = CollectionPages.NothingBlocked(Site);

            Assert.Contains(
                $"<h1>{CollectionPages.NothingBlockedTitle}</h1>" +
                $"<p class=\"lead\">{System.Net.WebUtility.HtmlEncode(CollectionFlows.DeletedAlreadyNothingBlocked)}</p>" +
                "<p><a href=\"/collections/\">All collections</a></p>",
                html,
                StringComparison.Ordinal);
        }

        // Owner request, 2026-11-29: "if the deletion date says 2026-Nov-20, then it should be deleted at earliest at 2026-Nov-21" -
        // a page going at a midnight says the day before it, its last.
        [Fact]
        public void The_date_it_goes_is_its_last_day()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "U7", "12")) with { DeleteAtUtc = new DateTimeOffset(2026, 11, 21, 0, 0, 0, TimeSpan.Zero) };

            Assert.Contains("Will be deleted <b>2026-November-20</b>", Page(collection), StringComparison.Ordinal);
            Assert.Contains("<td class=\"date\">2026-November-20</td></tr>", CollectionPages.List(Site, Administrator, Token, [collection]), StringComparison.Ordinal);
            Assert.EndsWith("until it is deleted on 2026-November-20.", CollectionPages.SharingStoppedForGood(collection), StringComparison.Ordinal);
        }

        // Owner requests, 2026-11-28 ("the oscilloscope brand and model should be shown there") and 2026-11-29: "have "Board: .." as
        // the first top-line headline (biggest text), and do divide the hardware and board with a "|" and have both texts on each
        // side with <b></b> but not the |", then "below the headline of "Board: ..." the add the line with the oscilloscope and its
        // model: Oscilloscope: <b>Rigol</b> | <b>DS2202A</b>" - the collection's own headline after them; the bar over the page
        // keeps only the date it goes.
        [Fact]
        public void The_board_is_the_page_s_headline_the_oscilloscope_under_it_and_then_the_collection_s()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")) with { Oscilloscopes = ["Rigol | DS2202A"], BoardName = "250407 <long>" });

            Assert.Contains(
                "<h1 class=\"board\">Board: <b>Commodore 64</b> | <b>250407 &lt;long&gt; (PAL)</b></h1>" +
                "<p class=\"kit\">Oscilloscope: <b>Rigol</b> | <b>DS2202A</b></p>" +
                "<h2 class=\"headline\">No picture after changing the PLA</h2>",
                html,
                StringComparison.Ordinal);

            // Several, each its parts bold; one named before CRT put a "|" between brand and model is one part.
            Assert.Equal(
                "Oscilloscopes: <b>Rigol DS1054Z</b>, <b>Siglent</b> | <b>&lt;SDS&gt;</b>",
                CollectionPages.OscilloscopeLine(["Rigol DS1054Z", "Siglent | <SDS>"]));

            string meta = html[html.IndexOf("<div class=\"meta\">", StringComparison.Ordinal)..html.IndexOf("<div class=\"header-actions\">", StringComparison.Ordinal)];
            Assert.DoesNotContain("Commodore 64", meta, StringComparison.Ordinal);

            // No oscilloscope known (captures from before CRT kept it), no region: none said.
            string bare = Page(Collection(Capture(ShaA, "U7", "12")) with { Region = null });

            Assert.Contains("<h1 class=\"board\">Board: <b>Commodore 64</b> | <b>250407</b></h1><h2 class=\"headline\">", bare, StringComparison.Ordinal);
            Assert.DoesNotContain("class=\"kit\"", bare, StringComparison.Ordinal);
        }

        // Owner requests, 2026-11-28 ("the component display name as its headline - e.g. like this: "<b>U53</b> | <b>Dynamic RAM</b> |
        // <b>4164</b>"") and 2026-11-29 ("U21 | VIC-II | 8566 / Pin 2 | A14 .. and then the text at the right-side (so it has two
        // panels, left and right)"): a card's left panel is its component, each part bold - its label alone when CRT told nothing of
        // it - and its pin and signal; nothing typed on it, no right panel.
        [Fact]
        public void A_card_s_left_panel_is_its_component_and_its_pin()
        {
            CollectionComponent component = new("U53", "U53 | Dynamic <RAM> | 4164", null, null, null, null);

            string html = Page(Collection(Capture(ShaA, "U53", "2"), Capture(ShaB, "U8", "3")) with { Components = [component] });

            Assert.Contains(
                "<figcaption class=\"caption\"><div class=\"cap-left\"><div class=\"cap-title\"><b>U53</b> | <b>Dynamic &lt;RAM&gt;</b> | <b>4164</b></div>" +
                "<div class=\"cap-sub\">Pin 2 | /RAS</div></div></figcaption>",
                html,
                StringComparison.Ordinal);
            Assert.Contains("<div class=\"cap-title\"><b>U8</b></div>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<div class=\"cap-right\">", html, StringComparison.Ordinal);
        }

        // "Pin 2 | A14", the pin alone, the signal alone - or nothing.
        [Theory]
        [InlineData("2", "A14", "Pin 2 | A14")]
        [InlineData("2", null, "Pin 2")]
        [InlineData(null, "A14", "A14")]
        [InlineData(" ", " ", "")]
        public void A_pin_line_is_the_pin_and_its_signal(string? pin, string? signal, string line) =>
            Assert.Equal(line, CollectionPages.PinLineOf(Capture(ShaA, "U7", "1").Entry with { Pin = pin, SignalName = signal }));

        // Owner requests, 2026-11-29: "For each image, then do have an editable headline", "each thumbnail and image should show its
        // headline and description/note", "the text at the right-side": the card's right panel is its own headline over its note.
        [Fact]
        public void A_card_s_right_panel_is_its_own_headline_and_its_note()
        {
            CollectionImageRecord capture = Capture(ShaA, "U53", "2", caption: "Stays low\n<after> reset");

            string html = Page(Collection(capture with { Entry = capture.Entry with { Headline = "Stays <low>" } }, Capture(ShaB, "U8", "3", caption: "Fine")));

            Assert.Contains(
                "<div class=\"cap-sub\">Pin 2 | /RAS</div></div><div class=\"cap-right\"><div class=\"cap-headline\">Stays &lt;low&gt;</div>" +
                "<div class=\"cap-note\">Stays low\n&lt;after&gt; reset</div></div></figcaption>",
                html,
                StringComparison.Ordinal);

            // A note alone.
            Assert.Contains("<div class=\"cap-right\"><div class=\"cap-note\">Fine</div></div>", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // THE FOOTER OF A CAPTURE SEEN LARGE, AS THE OWNER DREW IT (2026-11-29): on the left "Component", "Pin" and the settings, each
        // value bold; in the middle its own headline and its note; on the right "Copy link" and "Download", "Component info" under
        // them. What is not known is left out.
        // ###########################################################################################
        [Fact]
        public void A_capture_seen_large_has_its_facts_its_text_and_its_buttons_as_drawn()
        {
            CollectionComponent component = new("U21", "U21 | VIC-II | 8566", null, null, null, [new CollectionPin("2", "A14", "Output", null, null)]);
            CollectionImageRecord capture = Capture(ShaA, "U21", "2", caption: "This is the image description,\nwith multiple lines");

            string html = Page(Collection(capture with { Entry = capture.Entry with { SignalName = "A14", ExpectedReading = null, Headline = "Bad <A14>" } }) with
            {
                Components = [component]
            });

            Assert.Contains(
                "<div class=\"footer\"><table class=\"m-facts\"><tbody>" +
                "<tr><th>Component</th><td><b>U21</b> | <b>VIC-II</b> | <b>8566</b></td></tr>" +
                "<tr><th>Pin</th><td><b>2</b> | <b>A14</b></td></tr>" +
                "<tr><th>T/DIV</th><td><b>100&#181;s</b></td></tr>" +
                "<tr><th>V/DIV</th><td><b>2V</b></td></tr>" +
                "<tr><th>Trigger level</th><td><b>1V</b></td></tr>" +
                "</tbody></table>" +
                "<div class=\"m-text\"><div class=\"m-headline\">Bad &lt;A14&gt;</div><div class=\"m-note\">This is the image description,\nwith multiple lines</div></div>" +
                "<div class=\"actions\">",
                html,
                StringComparison.Ordinal);

            Assert.Contains(
                $">{CollectionPages.CopyLink}</button><a class=\"btn\" href=\"{Site}/collections/k7mq3x9vbn2p/{ShaA}.png\" download=\"001-U21-2.png\">Download</a>" +
                $"<button type=\"button\" class=\"btn wide\" popovertarget=\"info.U21-2\">{CollectionPages.ComponentInfo}</button></div></div>",
                html,
                StringComparison.Ordinal);

            // Where it stood in the list is not in the owner's drawing.
            Assert.DoesNotContain("class=\"counter\"", html, StringComparison.Ordinal);
        }

        // A capture with only its label and nothing read back: the component alone.
        [Fact]
        public void A_capture_seen_large_leaves_out_what_is_not_known()
        {
            CollectionImageRecord capture = Capture(ShaA, "U8", "3");
            CollectionImageEntry bare = capture.Entry with { Pin = null, SignalName = null, TimePerDivision = null, VoltsPerDivision = null, TriggerLevel = null };

            string html = Page(Collection(capture with { Entry = bare }));

            Assert.Contains(
                "<table class=\"m-facts\"><tbody><tr><th>Component</th><td><b>U8</b></td></tr></tbody></table><div class=\"m-text\"></div>",
                html,
                StringComparison.Ordinal);
        }

        // Owner requests, 2026-11-28 ("it should not show any large images - only the thumbnails") and 2026-11-29 ("on the index page
        // of a collection only show the thumbnails - it should not show the larger images below"): each capture a card of the grid,
        // nothing under it - large only in the viewer.
        [Fact]
        public void The_page_itself_shows_its_captures_as_thumbnails_alone()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U8", "3")));

            Assert.Contains("<div class=\"grid\">", html, StringComparison.Ordinal);
            Assert.Equal(2, html.Split("<figure class=\"card\"").Length - 1);
            Assert.DoesNotContain("class=\"panel capture\"", html, StringComparison.Ordinal);
            Assert.DoesNotContain("capture-thumb", html, StringComparison.Ordinal);
            Assert.DoesNotContain("capture-", CollectionPages.Css, StringComparison.Ordinal);

            // Each capture's picture twice: its thumbnail, and its viewer's.
            Assert.Equal(2, html.Split($"src=\"{Site}/collections/k7mq3x9vbn2p/{ShaA}.png\"").Length - 1);
        }

        // Owner decision, 2026-11-25: "For the name of the collection I do not think any user identification should be shown" -
        // and since 2026-11-28 nobody is behind a collection but a key, whose hash is never shown.
        [Fact]
        public void The_page_names_nobody()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.DoesNotContain("shared by", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain(">Owner<", html, StringComparison.Ordinal);
            Assert.DoesNotContain(new string('f', 64), html, StringComparison.Ordinal);
        }

        // No title: the board heads it alone, and names its browser tab.
        [Fact]
        public void A_collection_with_no_title_is_named_by_its_board()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")) with { Title = null });

            Assert.Contains("<title>Oscilloscope captures of Commodore 64 250407 - Classic Repair Toolbox</title>", html, StringComparison.Ordinal);
            Assert.Contains("(PAL)</b></h1><p class=\"facts\">", html, StringComparison.Ordinal);
            Assert.DoesNotContain("class=\"headline\"", html, StringComparison.Ordinal);
        }

        // The administrator's delete refused says why at the top of the page (code review, 2026-11-27: the page came back with an
        // error status and no words).
        [Fact]
        public void A_refusal_with_no_form_to_say_it_in_is_said_at_the_top()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")), view: new CollectionPageView { PageErrors = ["That collection was deleted <now>."] });

            Assert.Contains("<div class=\"errors\" role=\"alert\"><p>That collection was deleted &lt;now&gt;.</p></div>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("role=\"alert\"", Page(Collection(Capture(ShaA, "U7", "12"))), StringComparison.Ordinal);
        }

        // *** NOTHING ANYBODY TYPED IS EVER READ AS MARKUP. ***
        [Fact]
        public void Every_word_the_owner_typed_is_shown_as_text()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "<b>U7</b>", "12", caption: "<script>alert(1)</script>")) with
            {
                Title = "<img src=x onerror=alert(1)>",
                Description = "\"quoted\" & <i>tagged</i>"
            };

            string html = Page(collection);

            Assert.DoesNotContain("<script>alert", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<img src=x", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<i>tagged", html, StringComparison.Ordinal);
            Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html, StringComparison.Ordinal);
            Assert.Contains("&quot;quoted&quot; &amp; &lt;i&gt;tagged&lt;/i&gt;", html, StringComparison.Ordinal);
        }

        [Fact]
        public void A_forum_link_carries_nothing_of_the_page()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.Contains(
                "<a href=\"https://www.lemon64.com/forum/viewtopic.php?t=1\" rel=\"nofollow ugc noopener noreferrer\">www.lemon64.com/forum/viewtopic.php?t=1</a>",
                html,
                StringComparison.Ordinal);
        }

        // A link to "#U7-12" lands on that capture's card.
        [Fact]
        public void Each_capture_s_card_has_an_anchor_of_its_own()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U7", "12"), Capture(new string('d', 64), "R 5", "1")));

            Assert.Contains("<figure class=\"card\" id=\"U7-12\">", html, StringComparison.Ordinal);
            Assert.Contains("<figure class=\"card\" id=\"U7-12-2\">", html, StringComparison.Ordinal);
            Assert.Contains("<figure class=\"card\" id=\"R-5-1\">", html, StringComparison.Ordinal);
        }

        [Fact]
        public void A_capture_s_picture_is_the_collection_s_own_address()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.Contains($"src=\"{Site}/collections/k7mq3x9vbn2p/{ShaA}.png\" width=\"800\" height=\"480\"", html, StringComparison.Ordinal);
        }

        // Owner decision, 2026-11-27: the baseline "is not relevant" - a capture seen large shows its own settings alone, the values
        // bold (owner request, 2026-11-29), one not read back left out.
        [Fact]
        public void A_capture_seen_large_shows_its_own_settings_their_values_bold_and_no_baseline()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12") with { Entry = Capture(ShaA, "U7", "12").Entry with { TriggerLevel = null, ExpectedReading = "<High>" } }));

            Assert.Contains(
                "<tr><th>Pin</th><td><b>12</b> | <b>/RAS</b></td></tr><tr><th>T/DIV</th><td><b>100&#181;s</b></td></tr><tr><th>V/DIV</th><td><b>2V</b></td></tr>" +
                "</tbody></table>",
                html,
                StringComparison.Ordinal);
            Assert.DoesNotContain("<th>Trigger level</th>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("aseline", html, StringComparison.Ordinal);

            // Never what it should read (owner request, 2026-11-29: "remove the "Expected reading", as this is not guaranteed to be
            // true for the reading the user does") - that is the pin's row of "Component info".
            Assert.DoesNotContain("<th>Expected reading</th>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("&lt;High&gt;", html, StringComparison.Ordinal);
        }

        // ---- The viewer and "Download all" (owner request, 2026-11-27: the owner's capture gallery's look) -------------------

        // Each card's picture and component open the capture's viewer; its previous and next go round, and "Download" saves it
        // under its place and anchor - with no script at all (:target).
        [Fact]
        public void Each_capture_opens_in_a_viewer_whose_previous_and_next_go_round()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U8", "3")));

            // Its card's picture, and the other capture's viewer's four areas - never its card's component (owner request,
            // 2026-11-29: "remove the link on the component - no need for that as the user can click the thumbnail image").
            Assert.Equal(5, html.Split("href=\"#view.U7-12\"").Length - 1);
            Assert.Contains("<div class=\"modal\" id=\"view.U7-12\"", html, StringComparison.Ordinal);

            // Owner requests, 2026-11-27: a big part of the left and the top goes back, of the right and the bottom on - and
            // 2026-11-29, each saying so: "The tooltip for navigating should e.g. show "Previous image"".
            Assert.Contains($"<a class=\"zone zone-left prev\" href=\"#view.U8-3\" title=\"{CollectionPages.PreviousImage}\"", html, StringComparison.Ordinal);
            Assert.Contains($"<a class=\"zone zone-right next\" href=\"#view.U8-3\" title=\"{CollectionPages.NextImage}\"", html, StringComparison.Ordinal);
            Assert.Contains($"<a class=\"zone zone-top prev\" href=\"#view.U8-3\" title=\"{CollectionPages.PreviousImage}\"", html, StringComparison.Ordinal);
            Assert.Contains($"<a class=\"zone zone-bottom next\" href=\"#view.U8-3\" title=\"{CollectionPages.NextImage}\"", html, StringComparison.Ordinal);
            Assert.Equal(("Previous image", "Next image"), (CollectionPages.PreviousImage, CollectionPages.NextImage));
            Assert.DoesNotContain("arrow)", html, StringComparison.Ordinal);

            Assert.Contains($"href=\"{Site}/collections/k7mq3x9vbn2p/{ShaA}.png\" download=\"001-U7-12.png\"", html, StringComparison.Ordinal);
            Assert.Contains($"href=\"#{CollectionPages.ViewerClosed}\"", html, StringComparison.Ordinal);
        }

        // Owner request, 2026-11-29: "When I ... close it, then it adds "#viewer.closed" to the URL address line ... remove it" - the
        // close (and Esc) still lands there without a script, and the script then takes it off the address again. (No test runs a
        // browser - this holds the script to the rule it was written by.)
        [Fact]
        public void A_viewer_closed_leaves_the_page_s_own_address()
        {
            Assert.Contains(
                $"closed=\"#{CollectionPages.ViewerClosed}\"",
                CollectionPages.Script,
                StringComparison.Ordinal);
            Assert.Contains(
                "function shut(){location.replace(closed);history.replaceState(null,\"\",location.pathname+location.search);}",
                CollectionPages.Script,
                StringComparison.Ordinal);
            Assert.Contains("if(c){e.preventDefault();shut();return;}", CollectionPages.Script, StringComparison.Ordinal);
        }

        // One capture: nothing to step to.
        [Fact]
        public void A_single_capture_s_viewer_has_no_previous_or_next()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.DoesNotContain("class=\"zone ", html, StringComparison.Ordinal);
        }

        // The viewers' ids hold a ".", which no capture's anchor does - so no capture can take a viewer's place.
        [Fact]
        public void A_viewer_s_id_is_never_a_capture_s_anchor()
        {
            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(
                [Capture(ShaA, "view", "U7-12").Entry, Capture(ShaB, "viewer", "closed").Entry]);

            Assert.DoesNotContain(anchors, anchor => anchor.Contains('.', StringComparison.Ordinal));
            Assert.DoesNotContain(CollectionPages.ViewerClosed, anchors);
        }

        // Owner requests, 2026-11-27: "show something like the component info window ... for this specific component and pin" - the
        // facts, CRT's drawing of the pinout with the pin marked, and the pins with this capture's highlighted - and 2026-11-29:
        // "Clicking "Component info" will show the information (including the drawn IC) from component info window in a new popup":
        // the browser's popover, opened by the button under the picture, with its own close - no script, no address of its own.
        [Fact]
        public void A_capture_seen_large_tells_of_its_component_its_pinout_and_its_pin_in_a_popup()
        {
            CollectionComponent component = new(
                "U7", "U7 | VIC-II | 6569", "IC | 6569 | DIP-40", "Video chip <b>", "Makes the picture",
                [new CollectionPin("11", "AEC", "Output", null, null), new CollectionPin("12", "/RAS", "Output", "RAS", "Pulsing\nLow [64K]")]);

            string html = Page(Collection(Capture(ShaA, "U7", "12", pinout: PinoutSha)) with { Components = [component] });

            Assert.Contains($"<button type=\"button\" class=\"btn wide\" popovertarget=\"info.U7-12\">{CollectionPages.ComponentInfo}</button>", html, StringComparison.Ordinal);
            Assert.Contains(
                "<div class=\"info\" id=\"info.U7-12\" popover>" +
                "<button type=\"button\" class=\"pop-close\" popovertarget=\"info.U7-12\" popovertargetaction=\"hide\" title=\"Close (Esc)\">&#215;</button>" +
                "<h3>Component: <b>U7</b> | <b>VIC-II</b> | <b>6569</b></h3><p class=\"muted\">IC | 6569 | DIP-40</p><p>Video chip &lt;b&gt;</p>",
                html,
                StringComparison.Ordinal);

            // After the footer, inside its viewer - never over the picture's corner or beside it.
            int footer = html.IndexOf("<div class=\"footer\">", StringComparison.Ordinal);
            Assert.True(html.IndexOf("<div class=\"info\" id=", StringComparison.Ordinal) > footer);
            Assert.DoesNotContain("<details", html, StringComparison.Ordinal);
            Assert.Contains($"<div class=\"info-body\"><div class=\"pinout-wrap\"><img class=\"pinout\" src=\"{Site}/collections/k7mq3x9vbn2p/{PinoutSha}.png\"", html, StringComparison.Ordinal);
            Assert.Contains("<div class=\"pins-wrap\"><table class=\"pins\">", html, StringComparison.Ordinal);

            // Shown only when open, so a browser with no popover shows nothing of it under the picture.
            Assert.Contains(".info{display:none;", CollectionPages.Css, StringComparison.Ordinal);
            Assert.Contains(".info:popover-open{display:block}", CollectionPages.Css, StringComparison.Ordinal);

            // The picture is never wider than its frame, which the pins' places over it fill (code review, 2026-11-29: on a phone
            // the picture was cut off at the frame's edge while the places were squeezed into it).
            Assert.Contains(".pinout-wrap{position:relative;flex:0 0 auto;max-width:min(460px,100%);", CollectionPages.Css, StringComparison.Ordinal);
            Assert.Contains(".info .pinout{display:block;max-width:100%;", CollectionPages.Css, StringComparison.Ordinal);
            Assert.Contains("alt=\"The pinout of U7, pin 12 marked\"", html, StringComparison.Ordinal);
            Assert.Contains("<tr class=\"here\" data-pin=\"12\"><td>12</td><td>/RAS</td><td>Output</td><td>RAS</td></tr>", html, StringComparison.Ordinal);
            Assert.Contains("<tr data-pin=\"11\"><td>11</td><td>AEC</td><td>Output</td><td></td></tr>", html, StringComparison.Ordinal);

            // No "Expected reading" column (owner request, 2026-11-30: "this might have been measured in a completely different
            // scenario") - the pin's reading is kept, never shown.
            Assert.Contains("<thead><tr><th>Pin</th><th>Name</th><th>Direction</th><th>Net</th></tr></thead>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("Expected reading", html, StringComparison.Ordinal);
            Assert.DoesNotContain("Pulsing", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "if possible then it works alike the application, where I both dynamically can choose a pin
        // from the table or the IC view" - every pin of the drawing an area over its picture, in thousandths of it, and a row in
        // the list, both marked by the pin's number so pointing at one lights the other (Script); a pin with a capture of its own
        // opens it from either, the capture shown's pin opening nothing, and a pin with none is only pointed at.
        // ###########################################################################################
        [Fact]
        public void In_component_info_a_pin_is_picked_from_the_drawing_or_the_list()
        {
            CollectionComponent component = new(
                "U7", "U7 | VIC-II | 6569", null, null, null,
                [new CollectionPin("11", "AEC", "Output", null, null), new CollectionPin("12", "/RAS", "Output", null, null), new CollectionPin("13", "/CAS", "Output", null, null)],
                PinoutAreas: [new CollectionPinArea(11, 0, 0.1, 0.3, 0.05), new CollectionPinArea(12, 0, 0.15, 0.3, 0.05), new CollectionPinArea(13, 0.7, 0.15, 0.3, 0.05)]);

            string html = Page(Collection(
                Capture(ShaA, "U7", "12", pinout: PinoutSha),
                Capture(ShaB, "U7", "11 [64K]", pinout: PinoutSha),
                Capture(new string('e', 64), "U8", "13")) with { Components = [component] });

            string info = html[html.IndexOf("<div class=\"info\" id=\"info.U7-12\"", StringComparison.Ordinal)..];
            info = info[..info.IndexOf("</div></div></div>", StringComparison.Ordinal)];

            Assert.Contains($"<p class=\"facts pick-hint\">{CollectionPages.PickAPin}</p>", info, StringComparison.Ordinal);
            Assert.Contains("<svg class=\"pin-areas\" viewBox=\"0 0 1000 1000\" preserveAspectRatio=\"none\">", info, StringComparison.Ordinal);

            // Pin 11 has a capture of its own ("11 [64K]" is pin 11): a link from its area and its row.
            Assert.Contains(
                "<a href=\"#view.U7-11--64K\"><rect class=\"pin-area go\" data-pin=\"11\" x=\"0\" y=\"100\" width=\"300\" height=\"50\">" +
                "<title>Pin 11 | AEC - Open the capture of pin 11</title></rect></a>",
                info,
                StringComparison.Ordinal);
            Assert.Contains(
                "<tr class=\"go\" data-pin=\"11\" data-go=\"#view.U7-11--64K\"><td><a href=\"#view.U7-11--64K\" title=\"Open the capture of pin 11\">11</a></td>",
                info,
                StringComparison.Ordinal);

            // The capture shown's pin: marked, no link. Pin 13 is U8's capture's, not this component's: pointed at only.
            Assert.Contains("<rect class=\"pin-area here\" data-pin=\"12\" x=\"0\" y=\"150\" width=\"300\" height=\"50\"><title>Pin 12 | /RAS</title></rect>", info, StringComparison.Ordinal);
            Assert.Contains("<tr class=\"here\" data-pin=\"12\"><td>12</td>", info, StringComparison.Ordinal);
            Assert.Contains("<rect class=\"pin-area\" data-pin=\"13\" x=\"700\" y=\"150\" width=\"300\" height=\"50\"><title>Pin 13 | /CAS</title></rect>", info, StringComparison.Ordinal);
            Assert.Contains("<tr data-pin=\"13\"><td>13</td>", info, StringComparison.Ordinal);

            // The script lights a pin in both, and a row of a pin with a capture opens it wherever it is clicked.
            Assert.Contains("a[i].classList.toggle(\"lit\",p!==null&&a[i].getAttribute(\"data-pin\")===p)", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains("e.target.closest(\"tr[data-go]\")", CollectionPages.Script, StringComparison.Ordinal);

            // A click beside the open popup only closes it - the browser lets that click through to what lies under it (code
            // review, 2026-11-29: it went on to the next capture) - its own button aside, which opens and closes it.
            // Only the click of that very press - a swipe ending in no click arms nothing (code review, 2026-11-29).
            Assert.Contains("eat=pop&&t.closest&&!pop.contains(t)&&!t.closest(\"[popovertarget]\")?Date.now():0;at=eat?t:null;},true);", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains("document.addEventListener(\"pointercancel\",function(){eat=0;},true);", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains(
                "if(eat&&Date.now()-eat<1500&&at&&(at===t||at.contains(t)||t.contains(at))){eat=0;e.preventDefault();e.stopPropagation();}else eat=0;},true);",
                CollectionPages.Script,
                StringComparison.Ordinal);
            Assert.Contains(".pin-area.lit,.pin-area:hover{fill:", CollectionPages.Css, StringComparison.Ordinal);
        }

        // No other pin with a capture: what pointing does, and nothing of opening.
        [Fact]
        public void A_pin_with_no_capture_of_its_own_is_only_pointed_at()
        {
            CollectionComponent component = new(
                "U7", null, null, null, null, [new CollectionPin("12", "/RAS", "Output", null, null)],
                PinoutAreas: [new CollectionPinArea(12, 0, 0.15, 0.3, 0.05)]);

            string html = Page(Collection(Capture(ShaA, "U7", "12", pinout: PinoutSha)) with { Components = [component] });

            Assert.Contains($"<p class=\"facts pick-hint\">{CollectionPages.PointAtAPin}</p>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("data-go=", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // A CRT before 18.3.0 sent no areas: the picture alone, nothing over it - and no word of pointing at a drawing that does
        // nothing (code review, 2026-11-29); with a capture of another pin, only that a row opens it. No drawing at all, the same.
        // ###########################################################################################
        [Fact]
        public void With_no_places_on_the_drawing_the_hint_names_no_drawing()
        {
            CollectionComponent component = new(
                "U7", null, null, null, null, [new CollectionPin("11", "AEC", "Output", null, null), new CollectionPin("12", "/RAS", "Output", null, null)]);

            string alone = Page(Collection(Capture(ShaA, "U7", "12", pinout: PinoutSha)) with { Components = [component] });

            Assert.DoesNotContain("class=\"facts pick-hint\"", alone, StringComparison.Ordinal);
            Assert.DoesNotContain("<svg class=\"pin-areas\"", alone, StringComparison.Ordinal);
            Assert.Contains($"<div class=\"pinout-wrap\"><img class=\"pinout\" src=\"{Site}/collections/k7mq3x9vbn2p/{PinoutSha}.png\" loading=\"lazy\" alt=\"The pinout of U7, pin 12 marked\"></div>", alone, StringComparison.Ordinal);

            string two = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U7", "11")) with { Components = [component] });

            Assert.Contains($"<p class=\"facts pick-hint\">{CollectionPages.OpenAPin}</p>", two, StringComparison.Ordinal);
            Assert.DoesNotContain(CollectionPages.PointAtAPin, two, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // The capture's pin is its row in the list as the drawing marks it - "2 [64K]" is pin 2 (code review, 2026-11-29: matched by
        // its words alone, the row "2" went unmarked and was a link to the very capture shown).
        // ###########################################################################################
        [Fact]
        public void A_capture_of_a_pin_written_with_its_variant_marks_the_pin_s_row()
        {
            CollectionComponent component = new("U7", null, null, null, null, [new CollectionPin("2", "A14", "Output", null, null)]);

            string html = Page(Collection(Capture(ShaA, "U7", "2 [64K]", pinout: PinoutSha)) with { Components = [component] });

            Assert.Contains("<tr class=\"here\" data-pin=\"2\"><td>2</td><td>A14</td>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("data-go=", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Code review, 2026-11-29, Security: CollectionRules refuses a collection whose page would write too much component info -
        // by a BOUND on what the page writes, which must stay above what it really writes whatever the text: so the page with its
        // components grows by no more than the bound says, even with every character as long as HTML makes it, and every list
        // full. With plain words the bound is no more than twice what is written, or it would refuse collections it need not.
        // ###########################################################################################
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void The_bound_on_component_info_is_above_what_the_page_writes(bool hardToEncode)
        {
            string Text(int length) => hardToEncode
                ? string.Concat(Enumerable.Repeat("\"<&'é", (length / 5) + 1))[..length]
                : string.Concat(Enumerable.Repeat("Pulsing ", (length / 8) + 1))[..length].Trim();

            CollectionComponent Component(string label) => new(
                label,
                $"{label} | {Text(40)} | 6569",
                Text(100),
                Text(200),
                Text(1000),
                Enumerable.Range(1, 40).Select(n => new CollectionPin($"{n}", Text(20), Text(10), Text(30), Text(100))).ToList(),
                Enumerable.Range(1, 40).Select(n => new CollectionPinArea(n, 0.123, 0.456, 0.0789, 0.0123)).ToList(),
                Enumerable.Range(1, 5).Select(_ => new CollectionReplacement(Text(50), Text(200))).ToList(),
                Enumerable.Range(1, 5).Select(n => new CollectionFile(Text(50), $"Datasheets/{n}.pdf", new string((char)('0' + n), 64))).ToList(),
                [
                    new CollectionLink(Text(50), "https://example.com/x?a=1&b=2&c=\"3\""),
                    new CollectionLink("", "https://example.com/plain?a=1&b=2"),
                    // A link with no name shows its path percent-escaped: a CJK character is nine (code review, 2026-11-29).
                    .. Enumerable.Range(0, hardToEncode ? 5 : 1).Select(n =>
                        new CollectionLink("", hardToEncode ? $"https://example.com/{n}{new string('中', 470)}{{}}" : "https://example.com/vic"))
                ]);

            CollectionComponent u7 = Component("U7"), u10 = Component("U10");
            var captures = new List<(string Sha, string Label, string Pin)>();

            for (int i = 0; i < 12; i++)
                captures.Add((i.ToString("x64", System.Globalization.CultureInfo.InvariantCulture), i < 8 ? "U7" : "U10", i < 8 ? $"{1 + i} [64K]" : $"{i}"));

            var view = new CollectionPageView { FileUrl = file => $"{Site}/app-data-v4-test-BETA/Data/Files/{file.Sha256[..2]}/{file.Sha256}.pdf" };

            CollectionRecord withInfo = Collection(captures.Select(c => Capture(c.Sha, c.Label, c.Pin, pinout: PinoutSha)).ToArray()) with { Components = [u7, u10] };
            CollectionRecord withoutInfo = Collection(captures.Select(c => Capture(c.Sha, c.Label, c.Pin)).ToArray());

            long written = Page(withInfo, view).Length - Page(withoutInfo, view).Length;
            long bound = CollectionRules.ComponentInfoLengthOf(withInfo.Images.Select(image => image.Entry).ToList(), [u7, u10]);

            Assert.True(written > 0);
            Assert.True(written <= bound, $"The page wrote {written} characters of component info, over the bound of {bound}.");

            if (!hardToEncode)
                Assert.True(bound <= 2 * written, $"The bound of {bound} is more than twice the {written} characters the page wrote.");
        }

        // ###########################################################################################
        // Code review, 2026-11-29, Security: what "Component info" shows the same for every capture of a component is worked out
        // ONCE per page - its files looked for on disk once each, not once per capture (300 captures of a component of 50 files
        // were 30,000 looks a view). Bytes two components list are looked for once.
        // ###########################################################################################
        [Fact]
        public void Each_file_of_the_components_is_looked_for_once_per_page()
        {
            string shared = new('1', 64), own = new('2', 64);
            CollectionFile datasheet = new("Datasheet", "Datasheets/4164.pdf", shared);

            CollectionComponent u9 = new("U9", "U9 | Dynamic RAM | 4164", null, null, null, null, Files: [datasheet, new CollectionFile("Notes", "Notes/u9.pdf", own)]);
            CollectionComponent u10 = new("U10", "U10 | Dynamic RAM | 4164", null, null, null, null, Files: [datasheet]);

            var asked = new List<string>();
            var view = new CollectionPageView
            {
                FileUrl = file =>
                {
                    asked.Add(file.Sha256);
                    return $"{Site}/app-data-v4/Data/Files/{file.Sha256[..2]}/{file.Sha256}.pdf";
                }
            };

            string html = Page(
                Collection(Capture(ShaA, "U9", "1"), Capture(ShaB, "U9", "2"), Capture(new string('e', 64), "U9", "3"), Capture(new string('f', 64), "U10", "1"))
                    with { Components = [u9, u10] },
                view);

            Assert.Equal([shared, own], asked);

            // Every capture's "Component info" still lists them.
            Assert.Equal(4, html.Split($"Files/11/{shared}.pdf\"").Length - 1);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "Also do show the other information in component info window, like files and links for the
        // component" - in the window's order, under the pins: replacement parts, files - a link where the server's trees keep their
        // bytes, left out where they do not - and links, which carry nothing of the page. Every word encoded; a part with nothing in
        // it has no heading.
        // ###########################################################################################
        [Fact]
        public void Component_info_lists_the_replacement_parts_files_and_links_of_the_component()
        {
            string published = new('1', 64), draftOnly = new('2', 64);

            CollectionComponent component = new(
                "U9", "U9 | Dynamic RAM | 4164", null, null, null, null,
                Replacements: [new CollectionReplacement("4164-15 <fast>", "Any speed\ngrade")],
                Files: [new CollectionFile("Datasheet <A>", "Datasheets/4164.pdf", published), new CollectionFile("Draft notes", "Notes/x.pdf", draftOnly)],
                Links: [new CollectionLink("The 4164 <explained>", "https://example.com/4164?a=1&b=2"), new CollectionLink("", "https://example.com/plain")]);

            var view = new CollectionPageView { FileUrl = file => file.Sha256 == published ? $"{Site}/app-data-v4/Data/Files/11/{published}.pdf" : null };

            string html = Page(Collection(Capture(ShaA, "U9", "2", pinout: PinoutSha)) with { Components = [component] }, view);

            Assert.Contains(
                "<h4>Replacement parts</h4><ul class=\"info-list\"><li><b>4164-15 &lt;fast&gt;</b><div class=\"text\">Any speed\ngrade</div></li></ul>" +
                $"<h4>Component files</h4><ul class=\"info-list\"><li><a href=\"{Site}/app-data-v4/Data/Files/11/{published}.pdf\" rel=\"noopener noreferrer\">Datasheet &lt;A&gt;</a></li></ul>" +
                "<h4>Component links</h4><ul class=\"info-list\">" +
                "<li><a href=\"https://example.com/4164?a=1&amp;b=2\" rel=\"nofollow ugc noopener noreferrer\">The 4164 &lt;explained&gt;</a></li>" +
                "<li><a href=\"https://example.com/plain\" rel=\"nofollow ugc noopener noreferrer\">example.com/plain</a></li></ul>",
                html,
                StringComparison.Ordinal);
            Assert.DoesNotContain("Draft notes", html, StringComparison.Ordinal);

            // No file anybody could open, and no lists at all: no headings.
            string bare = Page(Collection(Capture(ShaA, "U9", "2", pinout: PinoutSha)) with
            {
                Components = [component with { Replacements = null, Links = null }]
            });

            Assert.DoesNotContain("<h4>", bare, StringComparison.Ordinal);
        }

        // Owner request, 2026-11-29: "for the oscilloscope and model, then do not divide this with an "|" - just show "Brand
        // Model"" - in "All collections".
        [Theory]
        [InlineData("Rigol | DS2202A", "Rigol DS2202A")]
        [InlineData("Rigol DS1054Z", "Rigol DS1054Z")]
        [InlineData(" Siglent |  SDS1104X-E ", "Siglent SDS1104X-E")]
        public void An_oscilloscope_in_the_list_is_its_brand_and_model(string name, string shown) =>
            Assert.Equal(shown, CollectionPages.BrandAndModel(name));

        // A capture of a component CRT told nothing of (one taken before 2026-11-27) has no "Component info" to open; a column no
        // pin has is left out.
        [Fact]
        public void A_capture_whose_component_was_not_told_of_has_no_component_info()
        {
            string bare = Page(Collection(Capture(ShaA, "U7", "12")));

            // No element opens one - the page's script names the attribute (a click beside the popup, code review 2026-11-29).
            Assert.DoesNotContain("popovertarget=\"", bare, StringComparison.Ordinal);
            Assert.DoesNotContain("<div class=\"info\"", bare, StringComparison.Ordinal);
            Assert.DoesNotContain($">{CollectionPages.ComponentInfo}</button>", bare, StringComparison.Ordinal);

            string noNets = Page(Collection(Capture(ShaA, "U7", "12")) with
            {
                Components = [new CollectionComponent("u7", null, null, null, null, [new CollectionPin("12", "/RAS", "Output", null, null)])]
            });

            Assert.Contains("<thead><tr><th>Pin</th><th>Name</th><th>Direction</th></tr></thead>", noNets, StringComparison.Ordinal);
        }

        // Owner request, 2026-11-29: "The "Link" button in here should be renamed to "Copy link" and then all it should do is copying
        // the direct link to the image shown - it should not show a selection of link options" - the address that opens the page with
        // this capture large, and nothing else.
        [Fact]
        public void A_capture_seen_large_copies_its_own_link_and_nothing_else()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U8", "3")));

            Assert.Contains(
                $"<button type=\"button\" class=\"btn\" data-copy=\"{Site}/collections/k7mq3x9vbn2p#view.U7-12\">{CollectionPages.CopyLink}</button>",
                html,
                StringComparison.Ordinal);
            Assert.Contains($"data-copy=\"{Site}/collections/k7mq3x9vbn2p#view.U8-3\">Copy link</button>", html, StringComparison.Ordinal);
            Assert.Equal(2, html.Split("data-copy=").Length - 1);
            Assert.DoesNotContain(">Link</summary>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("[url=", html, StringComparison.Ordinal);
            Assert.DoesNotContain("share-", CollectionPages.Css, StringComparison.Ordinal);
        }

        // Owner request, 2026-11-27: the top left corner leads to CRT's project page, not the site's front page.
        [Fact]
        public void The_name_in_the_top_left_corner_leads_to_the_project_page() =>
            Assert.Contains(
                "<a class=\"brand-title\" href=\"https://github.com/HovKlan-DH/Classic-Repair-Toolbox\">Classic Repair Toolbox</a>",
                Page(Collection(Capture(ShaA, "U7", "12"))),
                StringComparison.Ordinal);

        [Fact]
        public void The_page_offers_every_capture_in_one_download()
        {
            Assert.Contains(
                $"<a class=\"btn\" href=\"{Site}/collections/k7mq3x9vbn2p/download\">Download 2 captures</a>",
                Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U8", "3"))),
                StringComparison.Ordinal);

            Assert.DoesNotContain("/download\"", Page(Collection()), StringComparison.Ordinal);
        }

        // A forum's link preview runs no script - the server's page carries the title and the first picture.
        [Fact]
        public void A_link_preview_gets_the_title_and_the_first_capture()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), Capture(ShaB, "U8", "3")));

            Assert.Contains("<meta property=\"og:title\" content=\"No picture after changing the PLA\">", html, StringComparison.Ordinal);
            Assert.Contains($"<meta property=\"og:image\" content=\"{Site}/collections/k7mq3x9vbn2p/{ShaA}.png\">", html, StringComparison.Ordinal);
            // Owner request, 2026-11-29: "shared with Classic Repair Toolbox" - "this sounds like advertising".
            Assert.Contains("<meta property=\"og:description\" content=\"2 oscilloscope captures of Commodore 64 - 250407 (PAL).\">", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Search_engines_are_asked_to_keep_nothing() =>
            Assert.Contains("<meta name=\"robots\" content=\"noindex, nofollow\">", Page(Collection(Capture(ShaA, "U7", "12"))), StringComparison.Ordinal);

        // Owner request, 2026-11-27: "a standard web page, explaining the deletion period has passed etc. ... what this was and
        // why it was deleted" - kept for good, naming nobody.
        [Theory]
        [InlineData(CollectionDeletedReasons.Expired, "It was deleted on 2027-January-26, as the time it was shared for had passed.")]
        [InlineData(CollectionDeletedReasons.Owner, "Whoever shared it deleted it on 2027-January-26")]
        [InlineData(CollectionDeletedReasons.Administrator, "It was taken down by the site&#39;s administrator on 2027-January-26")]
        public void A_deleted_collection_says_what_it_was_when_it_went_and_why(string reason, string why)
        {
            CollectionRecord gone = Collection() with { DeletedUtc = Created.AddMonths(2), DeletedReason = reason, Title = null };

            string html = CollectionPages.Deleted(gone);

            Assert.Contains($"<h1>{CollectionPages.DeletedTitle}</h1>", html, StringComparison.Ordinal);
            Assert.Contains(why, html, StringComparison.Ordinal);
            Assert.Contains("This page showed an oscilloscope collection", html, StringComparison.Ordinal);
            Assert.Contains("This page stays here for good", html, StringComparison.Ordinal);
            Assert.Contains("<span class=\"badge-red badge-large\">Deleted <b>2027-January-26</b></span>", html, StringComparison.Ordinal);
            Assert.Contains("What is Classic Repair Toolbox?", html, StringComparison.Ordinal);
            Assert.DoesNotContain("shared by", html, StringComparison.OrdinalIgnoreCase);
        }

        // Its owner stopped sharing it (migration 0028): to everybody else, only that - the page may come back under the link.
        [Fact]
        public void A_collection_its_owner_stopped_sharing_says_only_that_it_is_not_shared_at_the_moment()
        {
            string html = CollectionPages.SharingStopped(Collection(Capture(ShaA, "U7", "12")) with { UnsharedUtc = Created.AddDays(3) });

            Assert.Contains($"<h1>{CollectionPages.SharingStoppedTitle}</h1>", html, StringComparison.Ordinal);
            Assert.Contains("comes back under this same link", html, StringComparison.Ordinal);
            Assert.DoesNotContain(ShaA, html, StringComparison.Ordinal);
            Assert.DoesNotContain("No picture after changing the PLA", html, StringComparison.Ordinal);
            Assert.DoesNotContain("It went black", html, StringComparison.Ordinal);
        }

        // *** ONE NO KEY OWNS NEVER COMES BACK, AND SAYS SO (code review, 2026-11-28) *** - shared with an account before 17.0.0,
        // its sharing stopped then or by migration 0032 (its account locked): to everybody it stays offline until its date, and
        // the administrator is not told that "Share" in a CRT brings it back.
        [Fact]
        public void A_collection_no_key_owns_whose_sharing_stopped_says_it_stays_offline_until_it_goes()
        {
            CollectionRecord stopped = Collection(Capture(ShaA, "U7", "12")) with { OwnerKeyHash = null, UnsharedUtc = Created.AddDays(3) };

            string html = CollectionPages.SharingStopped(stopped);

            Assert.Contains(System.Net.WebUtility.HtmlEncode(CollectionPages.SharingStoppedForGood(stopped)), html, StringComparison.Ordinal);
            Assert.Contains("until it is deleted on 2027-November-26", html, StringComparison.Ordinal);
            Assert.DoesNotContain("comes back", html, StringComparison.Ordinal);

            string administrators = Page(stopped, view: AsAdministrator with { Offline = CollectionOffline.SharingStopped });

            Assert.Contains(System.Net.WebUtility.HtmlEncode(CollectionPages.OfflineSharingStoppedForGood), administrators, StringComparison.Ordinal);
            Assert.DoesNotContain(System.Net.WebUtility.HtmlEncode(CollectionPages.OfflineSharingStopped), administrators, StringComparison.Ordinal);
        }

        // The administrator sees it still, told that nobody else does - so it can be checked, and deleted.
        [Fact]
        public void A_collection_whose_sharing_stopped_tells_the_administrator_that_nobody_else_sees_it()
        {
            CollectionRecord stopped = Collection(Capture(ShaA, "U7", "12")) with { UnsharedUtc = Created.AddDays(3) };

            string html = Page(stopped, view: AsAdministrator with { Offline = CollectionOffline.SharingStopped });

            Assert.Contains(System.Net.WebUtility.HtmlEncode(CollectionPages.OfflineSharingStopped), html, StringComparison.Ordinal);
            Assert.Contains(ShaA, html, StringComparison.Ordinal);
            Assert.Contains("?remove=1", html, StringComparison.Ordinal);

            // Shown to all, the page says nothing of it.
            Assert.DoesNotContain("Not shared:", Page(Collection(Capture(ShaA, "U7", "12")), view: AsAdministrator), StringComparison.Ordinal);
        }

        // The policy allows the page's one style and its two scripts by their hashes - one changed without its hash would be
        // blocked, so each is one with its hash. The second, a deep capture's replay, fetches a recording - from this site alone.
        [Fact]
        public void The_policy_allows_the_page_s_own_style_and_scripts_and_nothing_else()
        {
            string policy = CollectionPages.ContentSecurityPolicy();
            string style = "sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionPages.Css)));
            string script = "sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionPages.Script)));

            Assert.Contains($"style-src '{style}'", policy, StringComparison.Ordinal);
            Assert.Contains($"script-src '{script}' '{CollectionReplay.ScriptHash}';", policy, StringComparison.Ordinal);
            Assert.Contains("connect-src 'self';", policy, StringComparison.Ordinal);

            // Pictures from this site alone - the captures and their pinout drawings; nothing of the published data since the
            // baseline went (2026-11-27).
            Assert.Contains("img-src 'self';", policy, StringComparison.Ordinal);
            Assert.Contains("default-src 'none'", policy, StringComparison.Ordinal);
            Assert.DoesNotContain("unsafe", policy, StringComparison.Ordinal);
        }

        // Owner request, 2026-11-29: "Using scrollwheel then it should scroll more rapidly ... it should work like scrolling in the
        // component info window" - a capture a turn of the wheel, never one every 350 ms; and "Component info" kept open from one
        // capture to the next. (No test runs a browser - this holds the script to the rule it was written by.)
        [Fact]
        public void The_wheel_goes_a_capture_a_turn_and_component_info_stays_open()
        {
            Assert.DoesNotContain("350", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains("if(Math.abs(d)>=50){sum=0;go(m,d>0?\".next\":\".prev\");return;}", CollectionPages.Script, StringComparison.Ordinal);
            // Kept WANTED open until the reader closes it - a capture with none in between does not end it (code review,
            // 2026-11-29) - and let go of with the viewer.
            Assert.Contains("if(e.newState===\"open\")want=true;else if(!moving)want=false;},true);", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains(
                "try{if(pop&&pop!==p)pop.hidePopover();if(p&&!p.matches(\":popover-open\"))p.showPopover();}catch(x){}moving=false;if(!m)want=false;",
                CollectionPages.Script,
                StringComparison.Ordinal);

            // Esc with the popup open is the popup's - the browser closes it, and the capture stays open; Up and Down scroll it while
            // it can scroll, Left and Right still go through the captures.
            Assert.Contains("if(pop&&e.key===\"Escape\")return;", CollectionPages.Script, StringComparison.Ordinal);
            Assert.Contains(
                "if(pop&&(e.key===\"ArrowDown\"||e.key===\"ArrowUp\")&&pop.scrollHeight>pop.clientHeight){pop.scrollBy(0,e.key===\"ArrowDown\"?60:-60);e.preventDefault();return;}",
                CollectionPages.Script,
                StringComparison.Ordinal);
        }

        // The script is the page's own fixed text, exactly as its hash allows it - nothing anybody typed reaches it.
        [Fact]
        public void The_page_carries_its_one_script_as_its_hash_allows_it()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12", caption: "</script><script>alert(1)</script>")));

            Assert.Equal(1, html.Split("<script>").Length - 1);
            Assert.Contains($"<script>{CollectionPages.Script}</script>", html, StringComparison.Ordinal);
        }

        // ---- A deep capture (owner request, 2026-12-03) ----------------------------------------------------------------------

        private static readonly string RecordingSha = new('9', 64);

        private const string View = "timeDiv=5E-07; voltsDiv=1; trigger=0.75; edge=falling; triggerAt=2.6E-05; zero=0.4";

        private static CollectionImageRecord DeepCapture(string sha, string label, string pin, string? view = null) =>
            Capture(sha, label, pin) is var capture ? capture with { Entry = capture.Entry with { RecordingSha256 = RecordingSha, RecordingView = view } } : capture;

        [Fact]
        public void A_deep_capture_says_so_on_its_thumbnail_and_is_replayed_seen_large()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12"), DeepCapture(ShaB, "U7", "13", View)));

            Assert.Equal(1, html.Split("<span class=\"deep\">Deep capture</span>").Length - 1);
            Assert.Equal(1, html.Split("<div class=\"replay\" role=\"status\"").Length - 1);
            Assert.Contains($"data-recording=\"{Site}/collections/k7mq3x9vbn2p/{RecordingSha}.crtrec\" data-view=\"{View}\"><span>{CollectionPages.ReadingRecording}</span></div>", html, StringComparison.Ordinal);

            // Nothing to press to replay it (owner request, 2026-12-06): it is replayed as it is opened.
            Assert.DoesNotContain("class=\"replay\" type", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<button type=\"button\" class=\"replay\"", html, StringComparison.Ordinal);

            // Its second script as its hash allows it, after the first.
            Assert.EndsWith($"<script>{CollectionPages.Script}</script><script>{CollectionReplay.Script}</script></body></html>", html, StringComparison.Ordinal);

            // As captured, it begins with no view.
            Assert.Contains("data-view=\"\"", Page(Collection(DeepCapture(ShaA, "U7", "12"))), StringComparison.Ordinal);
        }

        // A page with no recording carries nothing of the replay.
        [Fact]
        public void A_page_of_image_captures_has_no_replay()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")));

            Assert.DoesNotContain("data-recording", html, StringComparison.Ordinal);
            Assert.DoesNotContain(CollectionReplay.Script, html, StringComparison.Ordinal);
            Assert.DoesNotContain("Deep capture", html, StringComparison.Ordinal);
        }

        // "Reading the recording" is seen only once the script is there to read it - the picture alone without it - and stays off the
        // areas that go back and on.
        [Fact]
        public void Reading_the_recording_is_said_once_its_script_is()
        {
            Assert.Contains(".replay{display:none;", CollectionPages.Css, StringComparison.Ordinal);
            Assert.Contains(".replays .replay{display:block}", CollectionPages.Css, StringComparison.Ordinal);
            Assert.Contains("document.documentElement.classList.add(\"replays\");", CollectionReplay.Script, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // A DEEP CAPTURE OPENED LARGE IS REPLAYED AT ONCE (owner request, 2026-12-06: "it should show the same interactive virtual
        // oscilloscope"; asked, "Yes, straight away"): the script replays the capture opened whenever the address opens one - and the one
        // the page was opened on - with no click asked for; and as the replay covers the areas that go back and on, its bar has them as
        // buttons. No test runs a browser, so what is held is that the script is wired so.
        // ###########################################################################################
        [Fact]
        public void The_script_replays_the_capture_opened_with_no_click()
        {
            string script = CollectionReplay.Script;

            Assert.Contains("window.addEventListener(\"hashchange\", function () { dropLink(); replayShown(); });", script, StringComparison.Ordinal);
            Assert.EndsWith("document.documentElement.classList.add(\"replays\");\n  replayShown();\n})();\n", script, StringComparison.Ordinal);
            Assert.DoesNotContain("Stop replay", script, StringComparison.Ordinal);

            // Its one click of the page's own is "Copy link"'s, which copies a link to the view replayed (2026-12-08) - nothing it
            // replays waits for a click.
            int at = script.IndexOf("document.addEventListener(\"click\"", StringComparison.Ordinal);
            Assert.True(at >= 0);
            Assert.Equal(at, script.LastIndexOf("document.addEventListener(\"click\"", StringComparison.Ordinal));
            Assert.Contains("e.target.closest(\"[data-copy]\")", script.Substring(at, 200), StringComparison.Ordinal);

            foreach (string way in new[] { "[\".zone-left\", \"Previous image\"]", "[\".zone-right\", \"Next image\"]" })
                Assert.Contains(way, script, StringComparison.Ordinal);

            // The words those buttons say are the viewer's own for its areas.
            Assert.Equal("Previous image", CollectionPages.PreviousImage);
            Assert.Equal("Next image", CollectionPages.NextImage);
        }

        // ---- No comments (owner decision, 2026-11-28: "do remove comment possibilities etc.") -------------------------------

        // Nobody writes on the page any more - signed in as the administrator neither: no comment form, no comment count.
        [Fact]
        public void The_page_takes_no_comment_from_anybody()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "U7", "12"));

            foreach (string html in new[] { Page(collection), Page(collection, view: AsAdministrator) })
            {
                Assert.DoesNotContain("<textarea", html, StringComparison.Ordinal);
                Assert.DoesNotContain("omment", html, StringComparison.Ordinal);
                Assert.Contains("<div class=\"cap-sub\">Pin 12 | /RAS</div>", html, StringComparison.Ordinal);
            }
        }

        // The page names no way in for anybody: the website's sign-in is the administrator's alone.
        [Fact]
        public void Signed_out_the_page_offers_no_sign_in() =>
            Assert.DoesNotContain("sign-in", Page(Collection(Capture(ShaA, "U7", "12"))), StringComparison.Ordinal);

        [Fact]
        public void The_policy_lets_the_page_s_forms_post_to_this_site_alone() =>
            Assert.Contains("form-action 'self'", CollectionPages.ContentSecurityPolicy(), StringComparison.Ordinal);

        // ---- The administrator: "All collections" and the delete -----------------------------------------------------------

        private static readonly CollectionViewer Administrator = new(9, "Dennis@CRT", true);

        private static readonly CollectionViewer AMaintainer = new(7, "Bo", false);

        private const string Token = "0123456789abcdef0123456789abcdef";

        private static readonly CollectionPageView AsAdministrator = new() { Viewer = Administrator, Csrf = Token };

        private static CollectionRecord Listed(string id, string title, int captures) =>
            Collection() with { Id = id, Title = title, ImageCount = captures };

        // Owner request, 2026-11-30: "When viewing a collection on web, and I am the admin, then I do not want to see these texts and
        // links, "Signed in as Dennis@CRT | All collections | Sign out"" - "All collections" keeps who is signed in and the way out.
        [Fact]
        public void The_administrator_s_collection_page_says_nothing_of_signing_in_and_the_list_does()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")), view: AsAdministrator);

            Assert.DoesNotContain("Signed in as", html, StringComparison.Ordinal);
            Assert.DoesNotContain($"<a href=\"{Site}/collections/\">{CollectionPages.ListTitle}</a>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("/account/sign-out", html, StringComparison.Ordinal);

            // Still the administrator's way to delete it.
            Assert.Contains("Delete this collection</a>", html, StringComparison.Ordinal);

            string list = CollectionPages.List(Site, Administrator, Token, []);

            Assert.Contains("Signed in as <b>Dennis@CRT</b>", list, StringComparison.Ordinal);
            Assert.Contains($"action=\"{Site}/account/sign-out\"", list, StringComparison.Ordinal);
            Assert.Contains($"<input type=\"hidden\" name=\"csrf\" value=\"{Token}\">", list, StringComparison.Ordinal);
            Assert.Contains($"<input type=\"hidden\" name=\"return\" value=\"/collections/\">", list, StringComparison.Ordinal);
        }

        // Whoever shared it deletes it in CRT, which keeps its window in step - the web offers it to the administrator alone.
        [Fact]
        public void Only_the_administrator_is_offered_to_delete_the_collection_and_is_asked_first()
        {
            CollectionRecord collection = Collection(Capture(ShaA, "U7", "12"));

            Assert.DoesNotContain("?remove=1", Page(collection), StringComparison.Ordinal);
            Assert.DoesNotContain("?remove=1", Page(collection, view: new CollectionPageView { Viewer = AMaintainer, Csrf = Token }), StringComparison.Ordinal);

            string offered = Page(collection, view: AsAdministrator);

            Assert.Contains($"href=\"{Site}/collections/k7mq3x9vbn2p?remove=1\">Delete this collection</a>", offered, StringComparison.Ordinal);
            Assert.DoesNotContain("/delete\"", offered, StringComparison.Ordinal);

            string asked = Page(collection, view: AsAdministrator with { RemovingCollection = true });

            Assert.Contains(CollectionPages.RemoveQuestion, asked, StringComparison.Ordinal);
            Assert.Contains($"<form class=\"admin\" method=\"post\" action=\"{Site}/collections/k7mq3x9vbn2p/delete\">", asked, StringComparison.Ordinal);
            Assert.Contains($"<input type=\"hidden\" name=\"csrf\" value=\"{Token}\">", asked, StringComparison.Ordinal);

            // Owner request, 2026-11-30: "an option of NOT allowing the user to reshare this again" - unchecked as asked, so a
            // delete is what it always was.
            Assert.Contains(
                $"<label><input type=\"checkbox\" name=\"forGood\" value=\"1\"> {CollectionPages.ForGoodChoice}</label>" +
                $"<span class=\"facts\">{CollectionPages.ForGoodExplained}</span>",
                asked,
                StringComparison.Ordinal);
        }

        // A viewer that is no administrator - a maintainer's session, say - is shown the page as anybody is.
        [Fact]
        public void Nobody_else_is_asked_to_delete_it_whatever_the_link_says()
        {
            string html = Page(Collection(Capture(ShaA, "U7", "12")), view: new CollectionPageView { Viewer = AMaintainer, Csrf = Token, RemovingCollection = true });

            Assert.DoesNotContain(CollectionPages.RemoveQuestion, html, StringComparison.Ordinal);
            Assert.DoesNotContain("Signed in as", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "one collection per line and maybe in a table format, as this is more easy to overview with
        // many collections" - its headline, hardware and board, oscilloscope, images, views and deletion date ("You can decide the
        // order of the fields"): what it is about first, then its numbers, then its dates - the day it goes its last, a date to come
        // as the page's own badge says it (code review, 2026-11-28: "Deleted on" read as gone already).
        // ###########################################################################################
        [Fact]
        public void All_collections_is_a_table_a_collection_a_line()
        {
            string html = CollectionPages.List(Site, Administrator, Token,
            [
                Listed("annafirst222", "My PLA", 1) with { Oscilloscopes = ["Rigol | DS2202A", "Siglent | SDS1104X-E"], ViewCount = 1234 },
                Listed("bertfirst222", "Bert's VIC", 3) with { Region = null }
            ]);

            Assert.Contains($"<h1>{CollectionPages.ListTitle}</h1>", html, StringComparison.Ordinal);
            Assert.Contains("<h2>Every collection (2) <span class=\"badge\">Administrator</span></h2>", html, StringComparison.Ordinal);
            Assert.Contains(
                "<thead><tr><th>Headline</th><th>Hardware</th><th>Board</th><th>Oscilloscope</th><th class=\"num\">Images</th>" +
                "<th class=\"num\">Views</th><th>Shared</th><th>Deletion date</th></tr></thead>", html, StringComparison.Ordinal);

            Assert.Contains(
                $"<tr><td class=\"headline-cell\"><a href=\"{Site}/collections/annafirst222\">My PLA</a></td><td class=\"nowrap\">Commodore 64</td>" +
                "<td class=\"nowrap\">250407 (PAL)</td><td class=\"nowrap\">Rigol DS2202A<br>Siglent SDS1104X-E</td><td class=\"num\">1</td><td class=\"num\">1,234</td>" +
                "<td class=\"date\">2026-November-26</td><td class=\"date\">2027-November-26</td></tr>", html, StringComparison.Ordinal);

            // No region, no oscilloscope known (a capture taken before CRT kept it).
            Assert.Contains(
                "Bert&#39;s VIC</a></td><td class=\"nowrap\">Commodore 64</td><td class=\"nowrap\">250407</td><td class=\"nowrap\"><span class=\"muted\">-</span></td><td class=\"num\">3</td>" +
                "<td class=\"num\">0</td>", html, StringComparison.Ordinal);

            // Signed in, the way out comes back here; the list does not link to itself.
            Assert.Contains("<input type=\"hidden\" name=\"return\" value=\"/collections/\">", html, StringComparison.Ordinal);
            Assert.DoesNotContain($">{CollectionPages.ListTitle}</a>", html, StringComparison.Ordinal);
        }

        [Fact]
        public void A_collection_with_no_headline_says_so_in_the_list_and_still_links_to_its_page()
        {
            string html = CollectionPages.List(Site, Administrator, Token, [Listed("annafirst222", "x", 1) with { Title = null }]);

            Assert.Contains($"<a class=\"muted\" href=\"{Site}/collections/annafirst222\">{CollectionPages.NoHeadline}</a>", html, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "some kind of total counters, so I can see how many collections in total - active ones and
        // deleted ones" - every collection ever shared, whichever page of the list: the active ones and how many of them are
        // offline, the deleted ones and why they went, the images the active ones show and every page view.
        // ###########################################################################################
        [Fact]
        public void Every_collection_ever_shared_is_counted_over_the_list()
        {
            string html = CollectionPages.List(Site, Administrator, Token, [], totals: new CollectionTotals(
                All: 1500, Active: 12, NotShared: 2, Expired: 1400, ByOwner: 1, ByAdministrator: 87, Captures: 48, Views: 23456));

            Assert.Contains("<div class=\"stat-label\">Collections</div><div class=\"stat-value\">1,500</div><div class=\"stat-sub\">ever shared</div>", html, StringComparison.Ordinal);
            Assert.Contains("<div class=\"stat-label\">Active</div><div class=\"stat-value\">12</div><div class=\"stat-sub\">2 not shared - offline</div>", html, StringComparison.Ordinal);
            Assert.Contains("<div class=\"stat-label\">Deleted</div><div class=\"stat-value\">1,488</div><div class=\"stat-sub\">1,400 expired | 1 by whoever shared it | 87 by you</div>", html, StringComparison.Ordinal);
            Assert.Contains("<div class=\"stat-label\">Images</div><div class=\"stat-value\">48</div>", html, StringComparison.Ordinal);
            Assert.Contains("<div class=\"stat-label\">Page views</div><div class=\"stat-value\">23,456</div>", html, StringComparison.Ordinal);

            // Nothing deleted, nothing offline: those tiles say only their number.
            string none = CollectionPages.List(Site, Administrator, Token, [], totals: CollectionTotals.None);

            Assert.Contains("<div class=\"stat-label\">Active</div><div class=\"stat-value\">0</div></div>", none, StringComparison.Ordinal);
            Assert.Contains("<div class=\"stat-label\">Deleted</div><div class=\"stat-value\">0</div></div>", none, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "Maybe also some graphs showing created collections per day - which will of course be none or
        // nearly none in the beginning": 30, 90 or 365 days, the one shown in bold and the others links keeping the list's page;
        // how many in all under it, and the days with any as a table.
        // ###########################################################################################
        [Fact]
        public void The_new_collections_per_day_are_charted_over_the_list_in_a_range_picked()
        {
            var today = new DateOnly(2026, 11, 29);
            IReadOnlyList<CollectionsOnDay> perDay = CollectionListFlows.PerDay([new(today.AddDays(-1), 3), new(today, 1)], today, 90);

            string html = CollectionPages.List(Site, Administrator, Token, [], page: 2, hasOlder: false, perDay: perDay);

            Assert.Contains(
                "<h2>New collections per day <span class=\"range\"><a href=\"/collections/?page=2\">30 days</a> | <b>90 days</b> | " +
                "<a href=\"/collections/?page=2&amp;days=365\">365 days</a></span></h2>", html, StringComparison.Ordinal);
            Assert.Contains("<svg class=\"chart\"", html, StringComparison.Ordinal);
            Assert.Contains("4 new collections in the last 90 days.", html, StringComparison.Ordinal);
            Assert.Contains("<tr><td>2026-November-29 (Sunday)</td><td class=\"num\">1</td></tr><tr><td>2026-November-28 (Saturday)</td><td class=\"num\">3</td></tr>", html, StringComparison.Ordinal);

            // The pages of the list keep the range.
            Assert.Contains("<a href=\"/collections/?days=90\">Newer collections</a>", html, StringComparison.Ordinal);

            string empty = CollectionPages.List(Site, Administrator, Token, [], perDay: CollectionListFlows.PerDay([], today, 30));

            Assert.Contains("None in the last 30 days.", empty, StringComparison.Ordinal);
            Assert.DoesNotContain("<details", empty, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(1, 30, "/collections/?page=1")]
        [InlineData(2, 30, "/collections/?page=2")]
        [InlineData(1, 90, "/collections/?days=90")]
        [InlineData(3, 365, "/collections/?page=3&days=365")]
        public void A_link_to_the_list_names_only_what_is_not_as_it_starts(int page, int days, string link) =>
            Assert.Equal(link, CollectionPages.ListLink(Site, page, days));

        [Fact]
        public void All_collections_marks_one_whose_sharing_its_owner_stopped()
        {
            string html = CollectionPages.List(Site, Administrator, Token,
                [Listed("annafirst222", "My PLA", 1) with { UnsharedUtc = Created.AddDays(1) }, Listed("annasecond22", "My VIC", 1)]);

            Assert.Equal(1, html.Split($"<span class=\"flag\">{CollectionPages.NotSharedFlag}</span>").Length - 1);
            Assert.Contains($"My PLA</a> <span class=\"flag\">{CollectionPages.NotSharedFlag}</span>", html, StringComparison.Ordinal);
        }

        // A page of a longer list is numbered, with the way to the newer and the older ones (code review, 2026-11-28).
        [Fact]
        public void A_page_of_a_long_list_is_numbered_and_links_to_the_newer_and_the_older_ones()
        {
            string html = CollectionPages.List(Site, Administrator, Token, [Listed("annafirst222", "My PLA", 1)], page: 2, hasOlder: true);

            Assert.Contains("<h2>Every collection, newest first - page 2 <span class=\"badge\">Administrator</span></h2>", html, StringComparison.Ordinal);
            Assert.Contains("<a href=\"/collections/?page=1\">Newer collections</a> | <a href=\"/collections/?page=3\">Older collections</a>", html, StringComparison.Ordinal);

            string first = CollectionPages.List(Site, Administrator, Token, [Listed("annafirst222", "My PLA", 1)], page: 1, hasOlder: true);

            Assert.Contains("page 1", first, StringComparison.Ordinal);
            Assert.DoesNotContain("Newer collections", first, StringComparison.Ordinal);
            Assert.Contains("?page=2\">Older collections</a>", first, StringComparison.Ordinal);
        }

        [Fact]
        public void An_empty_list_says_so() =>
            Assert.Contains("<h2>Every collection (0) <span class=\"badge\">Administrator</span></h2><p class=\"muted\">None.</p>",
                CollectionPages.List(Site, Administrator, Token, []), StringComparison.Ordinal);

        [Fact]
        public void Every_word_typed_is_shown_as_text_in_the_list()
        {
            string html = CollectionPages.List(Site, Administrator with { DisplayName = "<i>Dennis</i>" }, Token,
                [Listed("annafirst222", "<script>alert(1)</script>", 1) with
                {
                    BoardName = "<b>250407</b>", HardwareName = "<u>C64</u>", Region = "<s>PAL</s>", Oscilloscopes = ["<img src=x>"]
                }]);

            Assert.DoesNotContain("<script>alert", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<i>Dennis</i>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<b>250407</b>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<u>C64</u>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<s>PAL</s>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<img src=x>", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Signed_out_the_list_says_it_is_the_administrator_s_and_how_to_sign_in_and_come_back_to_it()
        {
            string html = CollectionPages.ListSignedOut(Site);

            Assert.Contains("is the site's administrator's", html, StringComparison.Ordinal);
            Assert.Contains($"{Site}/account/sign-in?return=%2Fcollections%2F\">Sign in</a>", html, StringComparison.Ordinal);
            Assert.Contains("sign-in?return=%2Fcrt-test%2Fcollections%2F", CollectionPages.ListSignedOut(Site + "/crt-test"), StringComparison.Ordinal);
        }
    }
}
