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

        // ###########################################################################################
        // Code review, 2026-11-29, Security: a body of 2 MiB holds some 700,000 empty captures. Each said its own problems - an
        // answer of a hundred megabytes - and the page's size was worked out over them all, with their anchors made unique in a
        // square of the time. A list longer than it may be is said as that alone; and of any collection at most
        // MaximumProblemsSaid problems are said, the rest counted.
        // ###########################################################################################
        [Fact]
        public void A_list_longer_than_it_may_be_is_said_as_that_alone()
        {
            CollectionImageEntry[] same = Enumerable.Repeat(Image("not a checksum", "U1", "1"), 50_000).ToArray();

            Assert.Equal(
                ["A collection holds at most 300 captures - this one has 50000."],
                CollectionRules.ProblemsOf(Content(same), Now));

            CollectionComponent many = new("U1", null, null, null, null, Enumerable.Repeat<CollectionPin>(null!, 50_000).ToList());

            Assert.Equal(
                [$"U1: a component lists at most {CollectionRules.MaximumPinsPerComponent} pins."],
                CollectionRules.ProblemsOf(Content(Image(Sha, "U1", "1")) with { Components = [many] }, Now));

            Assert.Equal(
                [$"A collection tells of at most {CollectionRules.MaximumImages} components."],
                CollectionRules.ProblemsOf(Content(Image(Sha, "U1", "1")) with { Components = Enumerable.Repeat<CollectionComponent>(null!, 50_000).ToList() }, Now));
        }

        // ###########################################################################################
        // Code-review loop, 2026-11-29, Security: every message named a component's label as sent, and the list was built whole -
        // 300 pins of a component labelled with two million characters were 1.2 GB of messages for one request. A label, pin or
        // capture is named shortened, and only the first problems are kept.
        // ###########################################################################################
        [Fact]
        public void A_problem_names_its_component_shortened_however_long_its_label()
        {
            string label = new('L', 200_000);
            CollectionComponent component = new(label, null, null, null, null, Enumerable.Repeat<CollectionPin>(null!, CollectionRules.MaximumPinsPerComponent).ToList());

            IReadOnlyList<string> problems = CollectionRules.ProblemsOf(Content(Image(Sha, "U1", "1")) with { Components = [component] }, Now);

            Assert.Equal(CollectionRules.MaximumProblemsSaid + 1, problems.Count);
            Assert.All(problems, problem => Assert.True(problem.Length < 200, problem[..Math.Min(problem.Length, 80)]));
            Assert.Contains($"{new string('L', 57)}...: a pin is empty.", problems);

            // A capture's too.
            IReadOnlyList<string> ofCapture = CollectionRules.ProblemsOf(Content(Image("bad", label, new string('P', 100_000))), Now);

            Assert.All(ofCapture, problem => Assert.True(problem.Length < 200, problem[..Math.Min(problem.Length, 80)]));
        }

        // A component's list over its count is said as that alone, as the captures and the pins are.
        [Fact]
        public void A_component_s_list_over_its_count_is_said_as_that_alone()
        {
            CollectionComponent component = new(
                "U1", null, null, null, null, null,
                [.. Enumerable.Repeat(new CollectionPinArea(1, 0, 0, 0.1, 0.1), CollectionRules.MaximumPinsPerComponent), new CollectionPinArea(1, 2, 2, 0.1, 0.1)],
                Files: [.. Enumerable.Repeat(new CollectionFile("Datasheet", "x.pdf", Sha), CollectionRules.MaximumComponentListLength), new CollectionFile(" ", "x.pdf", "bad")]);

            Assert.Equal(
                [
                    $"U1: a drawn pinout has at most {CollectionRules.MaximumPinsPerComponent} pins.",
                    $"U1: a component lists at most {CollectionRules.MaximumComponentListLength} files."
                ],
                CollectionRules.ProblemsOf(Content(Image(Sha, "U1", "1")) with { Components = [component] }, Now));
        }

        // Code-review loop, 2026-11-29, Security: the page looks each file of the components up on disk at a view, so a collection's
        // components list at most so many different files - by their bytes, eight RAM chips' one datasheet once.
        [Fact]
        public void A_collection_s_components_list_at_most_so_many_different_files()
        {
            CollectionComponent Listing(string label, int from, int count) => new(
                label, null, null, null, null, null,
                Files: Enumerable.Range(from, count).Select(n => new CollectionFile($"File {n}", "x.pdf", Hex(n))).ToList());

            CollectionComponent[] enough = Enumerable.Range(0, 6).Select(c => Listing($"U{c}", c * 50, 50)).ToArray();
            CollectionImageEntry[] images = Enumerable.Range(0, 6).Select(c => Image(Hex(10_000 + c), $"U{c}", "1")).ToArray();
            string tooMany = $"A collection's components list at most {CollectionRules.MaximumFilesPerCollection} different files.";

            Assert.DoesNotContain(tooMany, CollectionRules.ProblemsOf(Content(images) with { Components = enough }, Now));

            // The same bytes listed again are no more files; one more is.
            Assert.DoesNotContain(tooMany, CollectionRules.ProblemsOf(Content(images) with { Components = [.. enough[..5], Listing("U5", 0, 50)] }, Now));
            Assert.Contains(tooMany, CollectionRules.ProblemsOf(Content(images) with { Components = [.. enough[..5], Listing("U5", 250, 50), Listing("U6", 300, 1)] }, Now));
        }

        [Fact]
        public void At_most_so_many_problems_are_said_and_the_rest_counted()
        {
            CollectionImageEntry[] bad = Enumerable.Range(0, 100).Select(i => Image($"bad{i}", "U1", $"{i}")).ToArray();

            IReadOnlyList<string> problems = CollectionRules.ProblemsOf(Content(bad), Now);

            Assert.Equal(CollectionRules.MaximumProblemsSaid + 1, problems.Count);
            Assert.Equal("U1, pin 0: the capture's checksum is not one.", problems[0]);
            Assert.Equal($"... and {100 - CollectionRules.MaximumProblemsSaid} more.", problems[^1]);
        }

        // Many captures of one anchor are told apart as before ("-2", "-3", ...), however many - and an anchor a capture of its
        // own already has is passed over.
        [Fact]
        public void Captures_of_one_anchor_are_told_apart_in_turn()
        {
            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(
                [Image(Sha, "U7", "12-2"), .. Enumerable.Repeat(Image(Sha, "U7", "12"), 5000), Image(Sha, "u7", "12")]);

            Assert.Equal(["U7-12-2", "U7-12", "U7-12-3", "U7-12-4"], anchors.Take(4));
            Assert.Equal("U7-12-5001", anchors[^2]);
            Assert.Equal("u7-12-5002", anchors[^1]);
            Assert.Equal(anchors.Count, anchors.Distinct(StringComparer.OrdinalIgnoreCase).Count());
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

        // A deep capture (owner request, 2026-12-03): its recording by its checksum, its view one CRT can draw by.
        [Fact]
        public void A_deep_capture_names_its_recording_by_a_checksum_and_its_view_is_one()
        {
            CollectionImageEntry deep = Image(Sha) with { RecordingSha256 = new string('9', 64) };
            string longest = new RecordingView(
                1.2345678901234567e-7, 1.2345678901234567e-3, -1.2345678901234567e-3, -1.2345678901234567e-7, -1.2345678901234567e-1, "falling",
                new PulseTrigger(false, true, 1.2345678901234567e-7)).ToText();

            Assert.InRange(longest.Length, 1, CollectionRules.MaximumViewLength);
            Assert.Empty(CollectionRules.ProblemsOf(Content(deep), Now));
            Assert.Empty(CollectionRules.ProblemsOf(Content(deep with { RecordingView = longest }), Now));

            Assert.Contains("U7, pin 12: the deep capture's checksum is not one.", CollectionRules.ProblemsOf(Content(Image(Sha) with { RecordingSha256 = "nope" }), Now));

            foreach (string view in new[] { "<script>", "timeDiv=0; voltsDiv=1", new string('x', CollectionRules.MaximumViewLength + 1) })
                Assert.Contains("U7, pin 12: the view of its deep capture is not one.", CollectionRules.ProblemsOf(Content(deep with { RecordingView = view }), Now));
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

        // ###########################################################################################
        // The rest of the window (server 18.3.0; owner request, 2026-11-29: "it works alike the application ... Also do show the other
        // information in component info window, like files and links"): each pin's area inside the drawn pinout, a file named by a
        // checksum, a link a web address, nothing empty - and each list at most so long. The first problem of a list is said.
        // ###########################################################################################
        [Fact]
        public void A_component_s_pin_areas_replacement_parts_files_and_links_are_held_to_their_rules()
        {
            CollectionComponent component = new("U9", "U9 | Dynamic RAM | 4164", null, null, null, null,
                [new CollectionPinArea(1, 0, 0.04, 0.3, 0.09), new CollectionPinArea(16, 0.7, 0.04, 0.3, 0.09)],
                [new CollectionReplacement("4164-15", null)],
                [new CollectionFile("Datasheet", "Datasheets/4164.pdf", new string('c', 64))],
                [new CollectionLink("Explained", "https://example.com/4164")]);

            IReadOnlyList<string> ProblemsWith(CollectionComponent changed) =>
                CollectionRules.ProblemsOf(Content(Image(Sha)) with { Components = [changed] }, Now);

            Assert.Empty(ProblemsWith(component));

            Assert.Equal(["U9: a pin of the drawn pinout lies outside it."], ProblemsWith(component with { PinoutAreas = [new CollectionPinArea(1, 0.8, 0, 0.3, 0.1)] }));
            Assert.Equal(["U9: a pin of the drawn pinout lies outside it."], ProblemsWith(component with { PinoutAreas = [new CollectionPinArea(0, 0, 0, 0.3, 0.1)] }));
            Assert.Equal(["U9: a pin of the drawn pinout lies outside it."], ProblemsWith(component with { PinoutAreas = [new CollectionPinArea(1, double.NaN, 0, 0.3, 0.1)] }));
            Assert.Equal(["U9: a pin of the drawn pinout lies outside it."], ProblemsWith(component with { PinoutAreas = [new CollectionPinArea(1, 0, 0, 0, 0.1)] }));
            Assert.Equal(["U9: a replacement part is empty."], ProblemsWith(component with { Replacements = [new CollectionReplacement(" ", null)] }));
            Assert.Equal(["U9: a file's checksum is not one."], ProblemsWith(component with { Files = [new CollectionFile("Datasheet", "x.pdf", "../x")] }));
            Assert.Equal(["U9: a file has no name."], ProblemsWith(component with { Files = [new CollectionFile(" ", "x.pdf", new string('c', 64))] }));
            Assert.Equal(["U9: [javascript:alert(1)] is no web address."], ProblemsWith(component with { Links = [new CollectionLink("Bad", "javascript:alert(1)")] }));
            Assert.Equal(["U9: one of its links is empty."], ProblemsWith(component with { Links = [null!] }));

            Assert.Equal(
                [$"U9: a component lists at most {CollectionRules.MaximumComponentListLength} links."],
                ProblemsWith(component with { Links = Enumerable.Repeat(new CollectionLink("Explained", "https://example.com/4164"), CollectionRules.MaximumComponentListLength + 1).ToList() }));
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

            // Too many are said as that alone (code review, 2026-11-29: each of 500,000 links said its own problem).
            // Named by the box CRT's window labels them with (code review, 2026-11-29: "forum threads" named no box).
            Assert.Equal([$"\"Internet posts where this collection is shared\" holds at most {CollectionRules.MaximumForumLinks} links."], CollectionRules.ProblemsOf(content, Now));

            Assert.Equal(
                ["[javascript:alert(1)] in \"Internet posts where this collection is shared\" is no web address - a link starts with https:// or http://."],
                CollectionRules.ProblemsOf(content with { ForumLinks = ["https://www.lemon64.com/forum", "javascript:alert(1)"] }, Now));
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

        // ###########################################################################################
        // Code review, 2026-11-29, Security: the page writes a component's info with EVERY capture of it, so within every other
        // limit 300 captures of one component of 300 pins with long readings made a page of some 450 million characters at every
        // view. The info the page would write is bounded and added up over the captures, and a collection over the bound refused -
        // while a whole board's worth of captures, as people make them, is well within it. (The page writes no reading since
        // 2026-11-30 - owner request - so the bound counts none: the heavy component is heavy in its pins' names and nets.)
        // ###########################################################################################
        [Fact]
        public void A_collection_whose_page_would_repeat_too_much_component_info_is_refused()
        {
            CollectionComponent heavy = new(
                "U1", "U1", null, null, null,
                Enumerable.Range(1, CollectionRules.MaximumPinsPerComponent)
                    .Select(n => new CollectionPin(
                        n.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        new string('<', CollectionRules.MaximumNameLength),
                        "Output",
                        new string('<', CollectionRules.MaximumNameLength),
                        new string('<', CollectionRules.MaximumReadingLength)))
                    .ToList());

            // A reading, however long, is nothing the page writes - so nothing the bound counts.
            Assert.Equal(
                CollectionRules.ComponentInfoLengthOf([Image(Sha, "U1", "1")], [heavy]),
                CollectionRules.ComponentInfoLengthOf([Image(Sha, "U1", "1")], [heavy with { Pins = heavy.Pins!.Select(pin => pin with { Reading = null }).ToList() }]));

            CollectionContentRequest worst = Content(Enumerable.Range(0, CollectionRules.MaximumImages).Select(i => Image(Hex(i), "U1", "1")).ToArray())
                with { Components = [heavy] };

            Assert.Contains(CollectionRules.PageTooLarge, CollectionRules.ProblemsOf(worst, Now));

            // The same component captured once is nothing to refuse.
            Assert.DoesNotContain(CollectionRules.PageTooLarge, CollectionRules.ProblemsOf(worst with { Images = [Image(Sha, "U1", "1")] }, Now));
        }

        [Fact]
        public void A_whole_board_s_worth_of_captures_is_well_within_the_bound_on_component_info()
        {
            // 300 captures of eight 40-pin chips, nearly every pin of each.
            CollectionContentRequest chips = Content(Enumerable.Range(0, 300).Select(i => Image(Hex(i), $"U{1 + i / 38}", $"{1 + i % 38}")).ToArray())
                with { Components = Enumerable.Range(1, 8).Select(n => Chip($"U{n}", 40)).ToList() };

            long forChips = CollectionRules.ComponentInfoLengthOf(chips.Images, chips.Components!);

            Assert.InRange(forChips, 5_000_000, 9_000_000);
            Assert.DoesNotContain(CollectionRules.PageTooLarge, CollectionRules.ProblemsOf(chips, Now));

            // An 84-pin chip captured on every pin among 216 captures of 40-pin chips.
            CollectionContentRequest board = Content(
                    Enumerable.Range(0, 216).Select(i => Image(Hex(i), $"U{1 + i / 36}", $"{1 + i % 36}"))
                        .Concat(Enumerable.Range(1, 84).Select(pin => Image(Hex(1000 + pin), "U20", $"{pin}")))
                        .ToArray())
                with { Components = Enumerable.Range(1, 6).Select(n => Chip($"U{n}", 40)).Append(Chip("U20", 84)).ToList() };

            long forBoard = CollectionRules.ComponentInfoLengthOf(board.Images, board.Components!);

            Assert.InRange(forBoard, 7_000_000, 11_000_000);
            Assert.DoesNotContain(CollectionRules.PageTooLarge, CollectionRules.ProblemsOf(board, Now));
        }

        private static string Hex(int i) => i.ToString("x64", System.Globalization.CultureInfo.InvariantCulture);

        // A chip as the boards hold them: its pins named and read, each where it is on the drawing, two of each list.
        internal static CollectionComponent Chip(string label, int pins) =>
            new(
                label,
                $"{label} | VIC-II | 6569",
                "IC | 6569 | DIP-40",
                "Video interface chip, PAL",
                "Makes the picture and refreshes the dynamic RAM. A black screen with a working sound points here first, then at the RAM.",
                Enumerable.Range(1, pins).Select(n => new CollectionPin($"{n}", $"D{n}", "Output", $"VIC_D{n}", "Pulsing")).ToList(),
                Enumerable.Range(1, pins).Select(n => new CollectionPinArea(n, 0.05, 0.01 * (n % 90), 0.2, 0.01)).ToList(),
                [new CollectionReplacement("6569R5", "Any revision of the PAL chip"), new CollectionReplacement("6572", null)],
                [new CollectionFile("Datasheet", "Datasheets/6569.pdf", new string('1', 64)), new CollectionFile("Pinout", "Datasheets/6569-pins.pdf", new string('2', 64))],
                [new CollectionLink("Explained", "https://www.c64-wiki.com/wiki/VIC"), new CollectionLink("", "https://example.com/vic")]);
    }
}
