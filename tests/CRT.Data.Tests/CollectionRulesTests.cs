using Handlers.DataHandling;

namespace CRT.Data.Tests
{
    // ###########################################################################################
    // What a shared collection is (CollectionRules) - the rules CRT checks before sharing and the server as it takes one.
    // ###########################################################################################
    public class CollectionRulesTests
    {
        private static readonly DateTimeOffset Now = new(2026, 11, 26, 12, 0, 0, TimeSpan.Zero);

        private static readonly string Sha = new('a', 64);

        internal static CollectionImageEntry Image(string sha, string label = "U7", string? pin = "12") =>
            new(sha, label, pin, "/RAS", "Pulsing", "50us", "2V", "1V", null, CapturedUtc: null);

        internal static CollectionContentRequest Content(params CollectionImageEntry[] images) =>
            new("Commodore 64", "250407", "PAL", "No picture", "It went black.", [], CollectionRules.DeleteAt(Now, "1y"), images);

        [Fact]
        public void A_new_id_is_twelve_characters_none_of_which_looks_like_another()
        {
            for (int i = 0; i < 200; i++)
            {
                string id = CollectionRules.NewId();

                Assert.True(CollectionRules.IsId(id), id);
                Assert.DoesNotContain(id, c => c is '0' or 'o' or '1' or 'l' || char.IsUpper(c));
            }
        }

        [Theory]
        [InlineData("abcdefghijk")]
        [InlineData("abcdefghijkmn")]
        [InlineData("abcdefghijk0")]
        [InlineData("ABCDEFGHIJKM")]
        [InlineData("abcdefghij/x")]
        [InlineData(null)]
        public void Anything_else_is_no_id(string? id) => Assert.False(CollectionRules.IsId(id));

        // Owner request, 2026-11-29: "if the deletion date says 2026-Nov-20, then it should be deleted at earliest at 2026-Nov-21 (e.g.
        // 2026-Nov-21 00:00 or alike)": the date said is the page's last day, and it goes at the midnight after it, UTC.
        [Theory]
        [InlineData("1d", 2026, 11, 27)]
        [InlineData("1w", 2026, 12, 3)]
        [InlineData("1m", 2026, 12, 26)]
        [InlineData("1y", 2027, 11, 26)]
        [InlineData("6m", 2027, 11, 26)]
        [InlineData("5y", 2027, 11, 26)]
        [InlineData("2y", 2027, 11, 26)]
        [InlineData(null, 2027, 11, 26)]
        public void Each_lifetime_counts_from_the_day_it_is_chosen_to_the_end_of_its_last_day_and_anything_else_is_a_year(string? key, int year, int month, int day)
        {
            DateTimeOffset lastDay = new(year, month, day, 0, 0, 0, TimeSpan.Zero);

            Assert.Equal(lastDay.AddDays(1), CollectionRules.DeleteAt(Now, key));
            Assert.Equal(CollectionRules.DateText(lastDay), CollectionRules.DeleteDateText(CollectionRules.DeleteAt(Now, key)));

            // Shared in the first or the last moment of the day, it goes at the same midnight.
            Assert.Equal(lastDay.AddDays(1), CollectionRules.DeleteAt(new DateTimeOffset(2026, 11, 26, 0, 0, 0, TimeSpan.Zero), key));
            Assert.Equal(lastDay.AddDays(1), CollectionRules.DeleteAt(new DateTimeOffset(2026, 11, 26, 23, 59, 59, TimeSpan.Zero), key));
        }

        // A day of another time zone counts as UTC's, as every date of a collection is written.
        [Fact]
        public void A_share_s_day_is_its_UTC_day() =>
            Assert.Equal(
                new DateTimeOffset(2026, 11, 28, 0, 0, 0, TimeSpan.Zero),
                CollectionRules.DeleteAt(new DateTimeOffset(2026, 11, 27, 0, 30, 0, TimeSpan.FromHours(1)), "1d"));

        // A moment of deletion that is no midnight - kept by a CRT before 2026-11-29, or sent by one - goes at the end of its day,
        // and its date reads as that day; a midnight stays the midnight it is, its date the day before it.
        [Fact]
        public void A_moment_of_deletion_goes_at_the_end_of_its_day()
        {
            DateTimeOffset during = new(2026, 11, 20, 14, 37, 12, TimeSpan.Zero);
            DateTimeOffset midnight = new(2026, 11, 21, 0, 0, 0, TimeSpan.Zero);

            Assert.Equal(midnight, CollectionRules.AtTheEndOfItsDay(during));
            Assert.Equal(midnight, CollectionRules.AtTheEndOfItsDay(midnight));
            Assert.Equal("2026-November-20", CollectionRules.DeleteDateText(during));
            Assert.Equal("2026-November-20", CollectionRules.DeleteDateText(midnight));
        }

        // Owner request, 2026-11-28: "Update the "Delete in" list of options to: 1 day, 1 week, 1 month, 1 year".
        [Fact]
        public void The_choices_are_a_day_a_week_a_month_and_a_year_the_default()
        {
            Assert.Equal(["1 day", "1 week", "1 month", "1 year"], CollectionRules.Lifetimes.Select(lifetime => lifetime.Words));
            Assert.Equal("1 year", CollectionRules.LifetimeOf(CollectionRules.DefaultLifetimeKey).Words);

            // A "5 years" or "6 months" an earlier CRT kept reads as the default (owner decisions, 2026-11-27 and 2026-11-28).
            Assert.Equal("1 year", CollectionRules.LifetimeOf("5y").Words);
            Assert.Equal("1 year", CollectionRules.LifetimeOf("6m").Words);
        }

        // The shortest choice shares a collection the server takes: a day ahead is no date passed.
        [Fact]
        public void A_collection_kept_a_day_is_taken() =>
            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha)) with { DeleteAtUtc = CollectionRules.DeleteAt(Now, "1d") }, Now));

        // The oscilloscopes the captures were taken with (server 16.1.0): a few, each named.
        [Fact]
        public void The_oscilloscopes_are_held_to_their_limits()
        {
            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha)) with { Oscilloscopes = ["Rigol DS1054Z"] }, Now));

            Assert.Contains(
                $"A collection names at most {CollectionRules.MaximumOscilloscopes} oscilloscopes.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { Oscilloscopes = Enumerable.Range(0, CollectionRules.MaximumOscilloscopes + 1).Select(i => $"Scope {i}").ToList() }, Now));

            Assert.Contains("An oscilloscope's name is empty.", CollectionRules.ProblemsOf(Content(Image(Sha)) with { Oscilloscopes = [" "] }, Now));

            Assert.Contains(
                $"An oscilloscope's name is at most {CollectionRules.MaximumNameLength} characters.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { Oscilloscopes = [new string('x', CollectionRules.MaximumNameLength + 1)] }, Now));
        }

        [Fact]
        public void A_whole_collection_as_it_should_be_has_no_problem() =>
            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha)), Now));

        [Fact]
        public void One_saying_no_board_is_refused_saying_so()
        {
            IReadOnlyList<string> problems = CollectionRules.ProblemsOf(Content(Image(Sha)) with { BoardName = " " }, Now);

            Assert.Equal(["The collection does not say the board it is about."], problems);
        }

        [Fact]
        public void One_with_no_capture_is_refused() =>
            Assert.Contains("A collection holds at least one capture.", CollectionRules.ProblemsOf(Content(), Now));

        // "images": [null] in a body is said - the server answered 500 for it (code review, 2026-11-27).
        [Fact]
        public void An_empty_capture_is_refused_saying_so() =>
            Assert.Contains("A capture is empty.", CollectionRules.ProblemsOf(Content(Image(Sha), null!), Now));

        [Fact]
        public void One_with_more_captures_than_a_collection_holds_is_refused()
        {
            CollectionImageEntry[] images = Enumerable.Range(0, CollectionRules.MaximumImages + 1)
                .Select(i => Image(i.ToString("x64", System.Globalization.CultureInfo.InvariantCulture), pin: i.ToString(System.Globalization.CultureInfo.InvariantCulture)))
                .ToArray();

            Assert.Contains(CollectionRules.ProblemsOf(Content(images), Now), problem => problem.StartsWith("A collection holds at most 300 captures", StringComparison.Ordinal));
        }

        [Fact]
        public void The_same_capture_twice_is_refused_naming_where() =>
            Assert.Contains("U8, pin 3: the same capture is in the collection twice.", CollectionRules.ProblemsOf(Content(Image(Sha), Image(Sha, "U8", "3")), Now));

        [Fact]
        public void A_capture_not_named_by_a_checksum_is_refused() =>
            Assert.Contains("U7, pin 12: the capture's checksum is not one.", CollectionRules.ProblemsOf(Content(Image("../../etc/passwd")), Now));

        [Fact]
        public void A_pinout_drawing_not_named_by_a_checksum_is_refused()
        {
            CollectionImageEntry image = Image(Sha) with { PinoutSha256 = "nope" };

            Assert.Contains("U7, pin 12: the pinout drawing's checksum is not one.", CollectionRules.ProblemsOf(Content(image), Now));
        }

        // Owner decision, 2026-11-27: "The max years a collection can be shared is 1 year, and not 5 years".
        [Fact]
        public void A_date_passed_and_one_past_a_year_are_refused()
        {
            Assert.Contains(
                "The date it is deleted on has passed - choose how long to keep it again.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { DeleteAtUtc = Now.AddMinutes(-1) }, Now));

            Assert.Contains(
                "A collection is kept at most a year ahead - share it again to keep it longer.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { DeleteAtUtc = Now.AddYears(1).AddDays(3) }, Now));

            // A year to the day is the longest choice, kept to the end of that day - with room for a clock a little ahead, past
            // midnight already where the server's is not.
            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha)) with { DeleteAtUtc = CollectionRules.DeleteAt(Now.AddHours(20), "1y") }, Now));
            Assert.Empty(CollectionRules.ProblemsOf(
                Content(Image(Sha)) with { DeleteAtUtc = CollectionRules.DeleteAt(new DateTimeOffset(2026, 11, 27, 0, 5, 0, TimeSpan.Zero), "1y") },
                new DateTimeOffset(2026, 11, 26, 23, 58, 0, TimeSpan.Zero)));
        }

        // A capture's own headline (owner request, 2026-11-29) is one line, as long as a collection's title may be.
        [Fact]
        public void A_capture_s_headline_is_one_line_of_at_most_its_length()
        {
            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha) with { Headline = new string('H', CollectionRules.MaximumHeadlineLength) }), Now));

            Assert.Contains(
                $"U7, pin 12: the headline is at most {CollectionRules.MaximumHeadlineLength} characters.",
                CollectionRules.ProblemsOf(Content(Image(Sha) with { Headline = new string('H', CollectionRules.MaximumHeadlineLength + 1) }), Now));

            Assert.Contains("U7, pin 12: the headline is one line.", CollectionRules.ProblemsOf(Content(Image(Sha) with { Headline = "Low\nagain" }), Now));
        }

        // What CRT's component info window said of a component is held to lengths the page can show, each component once.
        [Fact]
        public void A_component_s_facts_are_held_to_their_limits()
        {
            CollectionComponent component = new("U7", "U7 | VIC-II | 6569", "IC | DIP-40", "Video chip", "Makes the picture",
                [new CollectionPin("12", "/RAS", "Output", "RAS", "Pulsing")]);

            Assert.Empty(CollectionRules.ProblemsOf(Content(Image(Sha)) with { Components = [component] }, Now));

            Assert.Contains(
                "u7: its facts are in the collection twice.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { Components = [component, component with { Label = "u7" }] }, Now));

            Assert.Contains(
                $"U7: a component lists at most {CollectionRules.MaximumPinsPerComponent} pins.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with
                {
                    Components = [component with { Pins = Enumerable.Range(1, CollectionRules.MaximumPinsPerComponent + 1).Select(pin => new CollectionPin($"{pin}", null, null, null, null)).ToList() }]
                }, Now));

            Assert.Contains(
                "A component's facts name no component.",
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { Components = [component with { Label = " " }] }, Now));
        }

        [Theory]
        [InlineData("https://www.lemon64.com/forum/viewtopic.php?t=12345", true)]
        [InlineData("http://www.forum64.de/index.php?thread/1/", true)]
        [InlineData("https://www.reddit.com/r/c64/comments/abc/", true)]
        [InlineData("www.lemon64.com/forum", false)]
        [InlineData("javascript:alert(1)", false)]
        [InlineData("ftp://example.com/x", false)]
        [InlineData("https://example.com/a b", false)]
        [InlineData("", false)]
        [InlineData(null, false)]
        public void A_forum_link_is_an_http_address_with_a_host(string? link, bool isLink) =>
            Assert.Equal(isLink, CollectionRules.IsForumLink(link));

        [Fact]
        public void A_link_that_is_not_one_is_refused_and_too_many_are_too()
        {
            CollectionContentRequest content = Content(Image(Sha)) with
            {
                ForumLinks = [.. Enumerable.Repeat("https://www.lemon64.com/forum", CollectionRules.MaximumForumLinks), "javascript:alert(1)"]
            };

            IReadOnlyList<string> problems = CollectionRules.ProblemsOf(content, Now);

            Assert.Contains($"A collection links to at most {CollectionRules.MaximumForumLinks} forum threads.", problems);
            Assert.Contains("[javascript:alert(1)] is no web address - a forum thread's link starts with https://.", problems);
        }

        [Fact]
        public void Words_longer_than_their_limit_are_refused_naming_them()
        {
            CollectionContentRequest content = Content(Image(Sha) with { Caption = new string('x', CollectionRules.MaximumCaptionLength + 1) }) with
            {
                Title = new string('t', CollectionRules.MaximumTitleLength + 1)
            };

            IReadOnlyList<string> problems = CollectionRules.ProblemsOf(content, Now);

            Assert.Contains($"The title is at most {CollectionRules.MaximumTitleLength} characters.", problems);
            Assert.Contains($"U7, pin 12: the note is at most {CollectionRules.MaximumCaptionLength} characters.", problems);
        }

        [Fact]
        public void Nothing_sent_is_said() => Assert.Equal(["Nothing was sent."], CollectionRules.ProblemsOf(null, Now));

        [Fact]
        public void A_capture_is_named_by_its_component_and_pin()
        {
            Assert.Equal("U7, pin 12", CollectionRules.WhereOf(Image(Sha)));
            Assert.Equal("C12", CollectionRules.WhereOf(Image(Sha, "C12", pin: null)));
        }

        [Fact]
        public void A_date_is_written_as_CRT_writes_dates() =>
            Assert.Equal("2026-November-26", CollectionRules.DateText(Now));

        [Fact]
        public void The_page_is_under_the_site_by_its_id()
        {
            Assert.Equal("https://classic-repair-toolbox.dk/collections/abc", CollectionRules.PageUrl("https://classic-repair-toolbox.dk", "abc"));
            Assert.Equal("https://classic-repair-toolbox.dk/crt-test/collections/abc", CollectionRules.PageUrl("https://classic-repair-toolbox.dk/crt-test/", "abc"));
        }

        // A capture's anchor never takes one of the page's own - a comment's "comment-12", its list's "comments-...", its box's
        // "comment-on-..." - so a mail's link to comment #12 never jumps to a component labelled "COMMENT" (code review, 2026-11-27).
        [Fact]
        public void A_capture_s_anchor_never_takes_a_comment_s()
        {
            static CollectionImageEntry Capture(string label, string? pin) =>
                new(new string('a', 64), label, pin, null, null, null, null, null, null, null);

            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(
                [Capture("COMMENT", "12"), Capture("Comments", "3"), Capture("comment-on", null), Capture("locked", null), Capture("U7", "12")]);

            Assert.Equal(["capture-COMMENT-12", "capture-Comments-3", "capture-comment-on", "capture-locked", "U7-12"], anchors);
        }
    }
}
