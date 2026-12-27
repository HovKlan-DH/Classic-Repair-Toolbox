using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // OSCILLOSCOPE COLLECTIONS (owner requests, 2026-11-25: "a possibility for a user to capture one or more oscilloscope images
    // and make that a "collection". Then that collection can be shared to the internet on various forums like Lemon64, Forum64
    // or Reddit ... the goal would be for the user to get input from the community"). EVERY RULE BOTH ENDS KEEP: what a
    // collection's id looks like, when it is deleted, and what it may hold - CRT checks a collection before it shares it, and
    // the server again as it takes it (CollectionFlows), in these words.
    //
    //   - A collection is ONE BOARD'S, made from captures taken in CRT's component info window, kept on the computer until it
    //     is shared (CRT's own store) - shared only from CRT, by anybody, NO ACCOUNT (owner decision, 2026-11-28: "Anybody, no
    //     account"): its page is owned by a key kept with it on that computer (IsOwnerKey).
    //   - Its page is https://classic-repair-toolbox.dk/collections/<id> - anybody with the link sees it, nobody gets a list of
    //     them, no search engine is asked to keep it, and it names nobody (owner decision, 2026-11-25).
    //   - "Delete in" 1 day, 1 week, 1 month or 1 year (the default), counted from every share - never past a year ahead - and
    //     the page goes once the day it names has ENDED (DeleteAt).
    // ###########################################################################################
    public static class CollectionRules
    {
        // ---------------------------------------------------------------------------------------
        // THE ID: 12 characters of lower-case letters and digits, none that looks like another (no 0, o, 1 or l) - it cannot be
        // guessed (32^12, 60 bits), and it is typed right from a screenshot.
        // ---------------------------------------------------------------------------------------
        public const string IdCharacters = "abcdefghijkmnpqrstuvwxyz23456789";

        public const int IdLength = 12;

        public static string NewId()
        {
            Span<char> id = stackalloc char[CollectionRules.IdLength];

            for (int i = 0; i < id.Length; i++)
                id[i] = CollectionRules.IdCharacters[RandomNumberGenerator.GetInt32(CollectionRules.IdCharacters.Length)];

            return new string(id);
        }

        public static bool IsId(string? id) =>
            id is { Length: CollectionRules.IdLength } && id.All(c => CollectionRules.IdCharacters.Contains(c, StringComparison.Ordinal));

        // ###########################################################################################
        // *** THE KEY A SHARED COLLECTION IS OWNED BY (owner decision, 2026-11-28: "Entirely remove the new "Account" possibility";
        // asked, "Anybody, no account"). *** 64 lower-case hex characters, 256 random bits, made by CRT as the collection is first
        // shared and kept with it on that computer alone - so only that computer changes or deletes its page. Sent with every
        // request (CollectionRoutes.OwnerKeyHeader); the server keeps nothing but its SHA-256, as it keeps a session's.
        // ###########################################################################################
        public const int OwnerKeyLength = 64;

        public static bool IsOwnerKey(string? key) =>
            key is { Length: CollectionRules.OwnerKeyLength } && key.All(c => c is (>= '0' and <= '9') or (>= 'a' and <= 'f'));

        public static string NewOwnerKey() => RandomNumberGenerator.GetHexString(CollectionRules.OwnerKeyLength, lowercase: true);

        // ---------------------------------------------------------------------------------------
        // "DELETE IN" (owner decisions, 2026-11-25: "no need to show the "2 years""; 2026-11-27: "The max years a collection can
        // be shared is 1 year, and not 5 years - however, every time the user shares it again, it resets its time"; 2026-11-28:
        // "1 day, 1 week, 1 month, 1 year"). Counted from the day it is SHARED - every share, so sharing it again keeps it another
        // day, week, month or year - never more than MaximumYearsAhead ahead. A "5y" or "6m" an earlier CRT kept reads as the
        // default (LifetimeOf).
        // ---------------------------------------------------------------------------------------
        public sealed record Lifetime(string Key, string Words, int Days, int Months);

        public static readonly IReadOnlyList<Lifetime> Lifetimes =
        [
            new("1d", "1 day", 1, 0),
            new("1w", "1 week", 7, 0),
            new("1m", "1 month", 0, 1),
            new("1y", "1 year", 0, 12)
        ];

        public const string DefaultLifetimeKey = "1y";

        public const int MaximumYearsAhead = 1;

        public static Lifetime LifetimeOf(string? key) =>
            CollectionRules.Lifetimes.FirstOrDefault(lifetime => string.Equals(lifetime.Key, key, StringComparison.Ordinal)) ??
            CollectionRules.Lifetimes.First(lifetime => lifetime.Key == CollectionRules.DefaultLifetimeKey);

        // ###########################################################################################
        // *** A PAGE GOES ONCE ITS DELETION DATE HAS ENDED, NEVER DURING IT (owner request, 2026-11-29: "if the deletion date says
        // 2026-Nov-20, then it should be deleted at earliest at 2026-Nov-21 (e.g. 2026-Nov-21 00:00 or alike)"). *** The date a
        // person reads is the page's LAST DAY (DeleteDateText) - the "Delete in" counted from the share, as UTC, as every date of a
        // collection is written (DateText) - and the moment kept is the midnight after it, UTC. Until 2026-11-29 it was the moment
        // of the share plus the choice, so a page shared at 14:37 went at 14:37 on the very day it said.
        // ###########################################################################################
        public static DateTimeOffset DeleteAt(DateTimeOffset from, string? lifetimeKey)
        {
            Lifetime lifetime = CollectionRules.LifetimeOf(lifetimeKey);
            DateTime lastDay = from.UtcDateTime.AddMonths(lifetime.Months).AddDays(lifetime.Days).Date;

            return new DateTimeOffset(lastDay.AddDays(1), TimeSpan.Zero);
        }

        // A moment of deletion moved to the end of its day - the midnight after it, UTC; a midnight stays. The server keeps every
        // date sent so (CollectionFlows), whichever CRT sent it.
        public static DateTimeOffset AtTheEndOfItsDay(DateTimeOffset deleteAt)
        {
            DateTime utc = deleteAt.UtcDateTime;

            return utc.TimeOfDay == TimeSpan.Zero ? new DateTimeOffset(utc, TimeSpan.Zero) : new DateTimeOffset(utc.Date.AddDays(1), TimeSpan.Zero);
        }

        // The deletion date a person reads - the page's last day, the day before the midnight it goes at: "2026-November-20" for a
        // page that goes at 2026-11-21 00:00. A moment that is no midnight (kept by a CRT before 2026-11-29) reads as its own day.
        public static string DeleteDateText(DateTimeOffset deleteAt) =>
            CollectionRules.DateText(CollectionRules.AtTheEndOfItsDay(deleteAt).AddTicks(-1));

        // The latest a deletion may be set to from `now` - the end of a year from now's day, and a day of room on top, so a date
        // worked out on a computer whose clock is a little ahead, just past midnight, is not refused.
        public static DateTimeOffset LatestDeleteAt(DateTimeOffset now) =>
            now.ToUniversalTime().AddYears(CollectionRules.MaximumYearsAhead).AddDays(2);

        // ---------------------------------------------------------------------------------------
        // WHAT A COLLECTION MAY HOLD. A 40-pin chip is 40 captures; a whole board's worth of chips a few hundred.
        // ---------------------------------------------------------------------------------------
        public const int MaximumImages = 300;

        public const int MaximumTitleLength = 120;

        public const int MaximumDescriptionLength = 4000;

        public const int MaximumCaptionLength = 1000;

        // A capture's own headline, typed in CRT's collection window (owner request, 2026-11-29: "For each image, then do have an
        // editable headline") - one line, as long as a collection's title may be.
        public const int MaximumHeadlineLength = 120;

        public const int MaximumNameLength = 100;

        public const int MaximumSettingLength = 40;

        // A deep capture's view as text (RecordingView.ToText), a pulse trigger's among it.
        public const int MaximumViewLength = 300;

        public const int MaximumForumLinks = 10;

        public const int MaximumLinkLength = 500;

        // The oscilloscopes the captures were taken with (server 16.1.0) - a few at most, each its vendor and model.
        public const int MaximumOscilloscopes = 10;

        // How many collections one INTERNET CONNECTION may share, and captures it may upload, in a day - an IPv4 address, or an
        // IPv6 /56, a household (no account says who shares, since server 17.0.0; CollectionFlows.ConnectionOf) - the server's,
        // said here so CRT says the same numbers.
        public const int MaximumCollectionsPerDay = 20;

        public const int MaximumUploadsPerDay = 1000;

        // And the bytes of those captures (code review, 2026-11-28, Security): 1,000 captures of 2 MB were 2 GB a day, one
        // connection alone enough to use up what everybody together may send in a day (CollectionFlows). A capture of an
        // oscilloscope's screen is some tens of KB, so this is still a thousand or more.
        public const long MaximumUploadBytesPerDay = 100L * 1024 * 1024;

        // ###########################################################################################
        // A link to a forum thread: an http or https address with a host, as typed - the page shows it as a link that carries
        // nothing of the page (rel="nofollow ugc noopener noreferrer").
        // ###########################################################################################
        public static bool IsForumLink(string? link)
        {
            string text = link?.Trim() ?? string.Empty;

            return text.Length is > 0 and <= CollectionRules.MaximumLinkLength &&
                   !text.Any(char.IsWhiteSpace) &&
                   Uri.TryCreate(text, UriKind.Absolute, out Uri? uri) &&
                   (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp) &&
                   uri.Host.Length > 0;
        }

        // ###########################################################################################
        // Everything wrong with a collection as sent - CRT before it shares, the server as it takes it. Images not uploaded yet
        // are the server's to say (CollectionFlows), as only it knows.
        // ###########################################################################################
        public static IReadOnlyList<string> ProblemsOf(CollectionContentRequest? content, DateTimeOffset now)
        {
            var problems = new SaidProblems();

            if (content is null)
            {
                problems.Add("Nothing was sent.");
                return problems.Said();
            }

            CollectionRules.Required(problems, content.HardwareName, "the hardware", "The hardware's name");
            CollectionRules.Required(problems, content.BoardName, "the board", "The board's name");
            CollectionRules.AtMost(problems, content.Region, CollectionRules.MaximumNameLength, "The region");
            CollectionRules.AtMost(problems, content.Title, CollectionRules.MaximumTitleLength, "The title");
            // The boxes named as CRT's collection window labels them (code review, 2026-11-29: "the description" and "forum threads"
            // named no box once they were renamed).
            CollectionRules.AtMost(problems, content.Description, CollectionRules.MaximumDescriptionLength, $"The \"{CollectionRules.NoteBox}\"");

            // ###########################################################################################
            // A LIST LONGER THAN IT MAY BE IS SAID AS THAT ALONE, ITS ROWS NOT LOOKED AT (code review, 2026-11-29, Security): a body
            // of 2 MiB holds some 700,000 empty captures, and each said its own problems - a hundred megabytes of answer, built for
            // one request anybody could send - and the page's size worked out over them took hours. Within every count, at most
            // MaximumProblemsSaid problems are said, the rest counted.
            // ###########################################################################################
            IReadOnlyList<string> links = content.ForumLinks ?? [];

            if (links.Count > CollectionRules.MaximumForumLinks)
            {
                problems.Add($"\"{CollectionRules.PostsBox}\" holds at most {CollectionRules.MaximumForumLinks} links.");
            }
            else
            {
                foreach (string link in links)
                {
                    if (!CollectionRules.IsForumLink(link))
                        problems.Add($"[{CollectionRules.Shortened(link)}] in \"{CollectionRules.PostsBox}\" is no web address - a link starts with https:// or http://.");
                }
            }

            if (content.DeleteAtUtc <= now)
                problems.Add("The date it is deleted on has passed - choose how long to keep it again.");
            else if (content.DeleteAtUtc > CollectionRules.LatestDeleteAt(now))
                problems.Add("A collection is kept at most a year ahead - share it again to keep it longer.");

            IReadOnlyList<CollectionImageEntry> images = content.Images ?? [];

            if (images.Count == 0)
                problems.Add("A collection holds at least one capture.");
            else if (images.Count > CollectionRules.MaximumImages)
                problems.Add($"A collection holds at most {CollectionRules.MaximumImages} captures - this one has {images.Count}.");

            var seen = new HashSet<string>(StringComparer.Ordinal);

            foreach (CollectionImageEntry? image in images.Count > CollectionRules.MaximumImages ? [] : images)
            {
                // "images": [null] in the body - said, never a crash the server answers 500 for (code review, 2026-11-27).
                if (image is null)
                {
                    problems.Add("A capture is empty.");
                    continue;
                }

                string where = CollectionRules.Shortened(CollectionRules.WhereOf(image));

                if (!DataTreeLayout.IsSha256(image.Sha256))
                    problems.Add($"{where}: the capture's checksum is not one.");
                else if (!seen.Add(image.Sha256))
                    problems.Add($"{where}: the same capture is in the collection twice.");

                if (string.IsNullOrWhiteSpace(image.ComponentLabel))
                    problems.Add("A capture names no component.");

                CollectionRules.AtMost(problems, image.ComponentLabel, CollectionRules.MaximumNameLength, $"{where}: the component");
                CollectionRules.AtMost(problems, image.Pin, CollectionRules.MaximumNameLength, $"{where}: the pin");
                CollectionRules.AtMost(problems, image.SignalName, CollectionRules.MaximumNameLength, $"{where}: the signal name");
                CollectionRules.AtMost(problems, image.ExpectedReading, CollectionRules.MaximumNameLength, $"{where}: the expected reading");
                CollectionRules.AtMost(problems, image.TimePerDivision, CollectionRules.MaximumSettingLength, $"{where}: T/DIV");
                CollectionRules.AtMost(problems, image.VoltsPerDivision, CollectionRules.MaximumSettingLength, $"{where}: V/DIV");
                CollectionRules.AtMost(problems, image.TriggerLevel, CollectionRules.MaximumSettingLength, $"{where}: the trigger level");
                CollectionRules.AtMost(problems, image.Caption, CollectionRules.MaximumCaptionLength, $"{where}: the note");
                CollectionRules.AtMost(problems, image.Headline, CollectionRules.MaximumHeadlineLength, $"{where}: the headline");

                if (image.Headline is { } headline && headline.Contains('\n', StringComparison.Ordinal))
                    problems.Add($"{where}: the headline is one line.");

                if (image.PinoutSha256 is not null && !DataTreeLayout.IsSha256(image.PinoutSha256))
                    problems.Add($"{where}: the pinout drawing's checksum is not one.");

                if (image.RecordingSha256 is not null && !DataTreeLayout.IsSha256(image.RecordingSha256))
                    problems.Add($"{where}: the deep capture's checksum is not one.");

                if (!string.IsNullOrWhiteSpace(image.RecordingView) &&
                    (image.RecordingView.Length > CollectionRules.MaximumViewLength || RecordingView.TryRead(image.RecordingView) is null))
                {
                    problems.Add($"{where}: the view of its deep capture is not one.");
                }
            }

            IReadOnlyList<CollectionComponent?> components = content.Components ?? [];

            CollectionRules.ComponentProblems(problems, components);

            // Only of a collection within its counts - each within its own, so the work is too.
            bool withinCounts =
                images.Count <= CollectionRules.MaximumImages && components.Count <= CollectionRules.MaximumImages &&
                components.All(component => (component?.Pins?.Count ?? 0) <= CollectionRules.MaximumPinsPerComponent &&
                                            (component?.PinoutAreas?.Count ?? 0) <= CollectionRules.MaximumPinsPerComponent &&
                                            (component?.Replacements?.Count ?? 0) <= CollectionRules.MaximumComponentListLength &&
                                            (component?.Files?.Count ?? 0) <= CollectionRules.MaximumComponentListLength &&
                                            (component?.Links?.Count ?? 0) <= CollectionRules.MaximumComponentListLength);

            if (withinCounts && CollectionRules.ComponentInfoLengthOf(images, components) > CollectionRules.MaximumComponentInfoLength)
                problems.Add(CollectionRules.PageTooLarge);

            if (withinCounts && CollectionRules.FilesOf(components) > CollectionRules.MaximumFilesPerCollection)
                problems.Add($"A collection's components list at most {CollectionRules.MaximumFilesPerCollection} different files.");

            IReadOnlyList<string?> oscilloscopes = content.Oscilloscopes ?? [];

            if (oscilloscopes.Count > CollectionRules.MaximumOscilloscopes)
            {
                problems.Add($"A collection names at most {CollectionRules.MaximumOscilloscopes} oscilloscopes.");
            }
            else
            {
                foreach (string? oscilloscope in oscilloscopes)
                {
                    if (string.IsNullOrWhiteSpace(oscilloscope))
                        problems.Add("An oscilloscope's name is empty.");
                    else
                        CollectionRules.AtMost(problems, oscilloscope, CollectionRules.MaximumNameLength, "An oscilloscope's name");
                }
            }

            return problems.Said();
        }

        // How many problems of one collection are said at most - the rest counted.
        public const int MaximumProblemsSaid = 30;

        // The collection window's boxes a refusal names - their labels in CollectionWindow.axaml are these.
        public const string NoteBox = "Oscilloscope image note";

        public const string PostsBox = "Internet posts where this collection is shared";

        public const string PostsBoxLabel = CollectionRules.PostsBox + " - one link per line";

        // ###########################################################################################
        // A COLLECTION THE ADMINISTRATOR DELETED FOR GOOD (owner request, 2026-11-30: "an option of NOT allowing the user to
        // reshare this again, as it might then have violated something"; server 20.0.0): what the server answers the CRT that
        // shared it - its page "gone" (410) in these words - and what that CRT's collection window then says, in place of
        // "Share makes a new page" (CollectionWindow.ForgetPage). One sentence both sides read, so they cannot disagree.
        // ###########################################################################################
        public const string TakenDownForGood =
            "The administrator took this collection's page down, and it may not be shared again - neither the collection nor its " +
            "captures.";

        // ###########################################################################################
        // How many different files the components of one collection list, by their bytes (code-review loop, 2026-11-29, Security):
        // the page links each where the server's data trees hold it, looked for on disk (the server's CollectionFileLinks) -
        // 300 components listing 50 made-up checksums each were 30,000 looks at a view. A board's components list a few dozen
        // (eight RAM chips one datasheet).
        // ###########################################################################################
        public const int MaximumFilesPerCollection = 300;

        private static int FilesOf(IReadOnlyList<CollectionComponent?> components) =>
            components
                .SelectMany(component => component?.Files ?? [])
                .Select(file => file?.Sha256)
                .OfType<string>()
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Count();

        // ---------------------------------------------------------------------------------------
        // THE COMPONENTS' FACTS (server 16.0.0): one per component captured at most, each as CRT's component info window shows it.
        // ---------------------------------------------------------------------------------------
        public const int MaximumComponentTextLength = 300;

        public const int MaximumPurposeLength = 4000;

        public const int MaximumPinsPerComponent = 300;

        public const int MaximumReadingLength = 1000;

        // A component's replacement parts, files and links (server 18.3.0) - each list at most this long, as a component info
        // window lists them.
        public const int MaximumComponentListLength = 50;

        // The highest pin number a drawn pinout's area names - a chip of a thousand pins is none CRT draws.
        public const int MaximumPinNumber = 999;

        private static void ComponentProblems(SaidProblems problems, IReadOnlyList<CollectionComponent?> components)
        {
            if (components.Count > CollectionRules.MaximumImages)
            {
                problems.Add($"A collection tells of at most {CollectionRules.MaximumImages} components.");
                return;
            }

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (CollectionComponent? component in components)
            {
                if (component is null || string.IsNullOrWhiteSpace(component.Label))
                {
                    problems.Add("A component's facts name no component.");
                    continue;
                }

                // Named in every message as Shortened - never as sent, which may be as long as the body (SaidProblems).
                string sent = component.Label.Trim();
                string label = CollectionRules.Shortened(sent);

                if (!seen.Add(sent))
                    problems.Add($"{label}: its facts are in the collection twice.");

                CollectionRules.AtMost(problems, sent, CollectionRules.MaximumNameLength, "A component's label");
                CollectionRules.AtMost(problems, component.Title, CollectionRules.MaximumComponentTextLength, $"{label}: the title");
                CollectionRules.AtMost(problems, component.CategoryLine, CollectionRules.MaximumComponentTextLength, $"{label}: the category");
                CollectionRules.AtMost(problems, component.Description, CollectionRules.MaximumComponentTextLength, $"{label}: the description");
                CollectionRules.AtMost(problems, component.Purpose, CollectionRules.MaximumPurposeLength, $"{label}: what it is there for");

                IReadOnlyList<CollectionPin?> pins = component.Pins ?? [];

                if (pins.Count > CollectionRules.MaximumPinsPerComponent)
                    problems.Add($"{label}: a component lists at most {CollectionRules.MaximumPinsPerComponent} pins.");

                foreach (CollectionPin? pin in pins.Count > CollectionRules.MaximumPinsPerComponent ? [] : pins)
                {
                    if (pin is null || string.IsNullOrWhiteSpace(pin.Pin))
                    {
                        problems.Add($"{label}: a pin is empty.");
                        continue;
                    }

                    string where = $"{label}, pin {CollectionRules.Shortened(pin.Pin)}";

                    CollectionRules.AtMost(problems, pin.Pin, CollectionRules.MaximumSettingLength, $"{label}: a pin");
                    CollectionRules.AtMost(problems, pin.Name, CollectionRules.MaximumNameLength, $"{where}: the name");
                    CollectionRules.AtMost(problems, pin.Direction, CollectionRules.MaximumSettingLength, $"{where}: the direction");
                    CollectionRules.AtMost(problems, pin.Net, CollectionRules.MaximumNameLength, $"{where}: the net");
                    CollectionRules.AtMost(problems, pin.Reading, CollectionRules.MaximumReadingLength, $"{where}: the expected reading");
                }

                CollectionRules.ComponentWindowProblems(problems, label, component);
            }
        }

        // ###########################################################################################
        // The rest of a component info window (server 18.3.0): where its pins are on the drawn pinout - each inside the picture -
        // and its replacement parts, files (by checksum) and links (http or https, as a forum thread's link is).
        // ###########################################################################################
        private static void ComponentWindowProblems(SaidProblems problems, string label, CollectionComponent component)
        {
            IReadOnlyList<CollectionPinArea?> areas = component.PinoutAreas ?? [];

            if (areas.Count > CollectionRules.MaximumPinsPerComponent)
                problems.Add($"{label}: a drawn pinout has at most {CollectionRules.MaximumPinsPerComponent} pins.");

            foreach (CollectionPinArea? area in areas.Count > CollectionRules.MaximumPinsPerComponent ? [] : areas)
            {
                if (!CollectionRules.IsPlaceOnPicture(area))
                {
                    problems.Add($"{label}: a pin of the drawn pinout lies outside it.");
                    break;
                }
            }

            CollectionRules.ListProblems(problems, label, "replacement parts", component.Replacements, replacement =>
                string.IsNullOrWhiteSpace(replacement.Title) && string.IsNullOrWhiteSpace(replacement.Note)
                    ? "a replacement part is empty"
                    : (replacement.Title?.Length ?? 0) > CollectionRules.MaximumComponentTextLength ||
                      (replacement.Note?.Length ?? 0) > CollectionRules.MaximumCaptionLength
                        ? "a replacement part is too long"
                        : null);

            CollectionRules.ListProblems(problems, label, "files", component.Files, file =>
                string.IsNullOrWhiteSpace(file.Name) ? "a file has no name"
                : file.Name.Length > CollectionRules.MaximumComponentTextLength || (file.FileName?.Length ?? 0) > CollectionRules.MaximumLinkLength ? "a file's name is too long"
                : !DataTreeLayout.IsSha256(file.Sha256) ? "a file's checksum is not one"
                : null);

            CollectionRules.ListProblems(problems, label, "links", component.Links, link =>
                (link.Name?.Length ?? 0) > CollectionRules.MaximumComponentTextLength ? "a link's name is too long"
                : !CollectionRules.IsForumLink(link.Url) ? $"[{CollectionRules.Shortened(link.Url ?? string.Empty)}] is no web address"
                : null);
        }

        // ###########################################################################################
        // HOW MUCH "COMPONENT INFO" THE PAGE WRITES (code review, 2026-11-29, Security). Every capture opened large carries its
        // component's facts in a popup of its own - its pinout picture marks that capture's pin, and the page works with no
        // script - so a component's facts are written once for EVERY capture of it. Within every other limit, 300 captures of one
        // component of 300 pins with long readings made a page of some 450 million characters, built at every view by anybody.
        // So the popups' HTML is bounded from above - each text as HTML encodes it, each row with its markup, each link with its
        // capture's real anchor - and added up over the captures; a collection over MaximumComponentInfoLength is refused, in
        // words, by CRT before it sends and by the server. A whole board's worth of captures is far below it: 300 captures of
        // 40-pin chips are some 7 million, a board's 84-pin chip captured on every pin among them some 9 million.
        // (CollectionPagesTests holds the bound above what the page really writes.)
        // ###########################################################################################
        public const long MaximumComponentInfoLength = 16_000_000;

        public const string PageTooLarge =
            "The collection's page would be too large: it shows each component's info with every capture of it. Share fewer " +
            "captures, or split them into two collections.";

        public static long ComponentInfoLengthOf(IReadOnlyList<CollectionImageEntry?> images, IReadOnlyList<CollectionComponent?> components)
        {
            ArgumentNullException.ThrowIfNull(images);
            ArgumentNullException.ThrowIfNull(components);

            List<CollectionImageEntry> shown = images.OfType<CollectionImageEntry>().ToList();
            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(shown);

            // The longest anchor of each component's captures - every link of its popup goes to one of them ("#view.<anchor>").
            var longestAnchor = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < shown.Count; i++)
            {
                string label = (shown[i].ComponentLabel ?? string.Empty).Trim();
                longestAnchor[label] = Math.Max(longestAnchor.GetValueOrDefault(label), anchors[i].Length + "view.".Length);
            }

            // Each label's component, the first that names it - as the page finds it (CollectionRecord.ComponentOf).
            var byLabel = new Dictionary<string, CollectionComponent>(StringComparer.OrdinalIgnoreCase);

            foreach (CollectionComponent? component in components)
            {
                if (component?.Label is { } named)
                    byLabel.TryAdd(named.Trim(), component);
            }

            var weights = new Dictionary<string, (long Info, long Title)>(StringComparer.OrdinalIgnoreCase);
            long total = 0;

            for (int i = 0; i < shown.Count; i++)
            {
                CollectionImageEntry image = shown[i];
                string label = (image.ComponentLabel ?? string.Empty).Trim();

                if (!weights.TryGetValue(label, out (long Info, long Title) weight))
                {
                    CollectionComponent? component = byLabel.GetValueOrDefault(label);

                    weight = component is null
                        ? (0, 0)
                        : (CollectionRules.InfoLengthOf(component, longestAnchor.GetValueOrDefault(label)), CollectionRules.TitleLengthOf(component));
                    weights[label] = weight;
                }

                // A capture's popup: its frame, its id twice ("info.<anchor>"), its headline and pinout picture, the facts of its
                // component - and the component's title, each part bold, on its card and in its viewer's facts as well.
                total += CollectionRules.InfoFrameLength + 2L * (anchors[i].Length + "info.".Length) +
                         2L * CollectionRules.Encoded(image.ComponentLabel) + CollectionRules.Encoded(image.Pin) +
                         weight.Info + 3L * weight.Title;
            }

            return total;
        }

        // The popup's own markup round what it holds - its close button, headings, hint, picture and the pins' table head.
        private const long InfoFrameLength = 1_500;

        // "<b>U7</b> | <b>VIC-II</b> | <b>6569</b>" - each part of the title bold.
        private static long TitleLengthOf(CollectionComponent component) =>
            CollectionRules.Encoded(component.Title) + 10L * ((component.Title?.Count(c => c == '|') ?? 0) + 1);

        private static long InfoLengthOf(CollectionComponent component, int anchor)
        {
            long length = CollectionRules.Encoded(component.CategoryLine) + CollectionRules.Encoded(component.Description) +
                          CollectionRules.Encoded(component.Purpose);

            var names = new Dictionary<int, long>();

            foreach (CollectionPin? pin in component.Pins ?? [])
            {
                if (pin is null)
                    continue;

                // Its row: the number twice (and as a link's words), a link to its capture twice, its three fields - never its
                // expected reading (owner request, 2026-11-30: measured "in a completely different scenario", not shown).
                length += 200 + 2L * anchor + 2L * CollectionRules.Encoded(pin.Pin) + CollectionRules.Encoded(pin.Name) +
                          CollectionRules.Encoded(pin.Direction) + CollectionRules.Encoded(pin.Net);

                if (ComponentVocabulary.PinNumberOf(pin.Pin) is int number)
                    names.TryAdd(number, CollectionRules.Encoded(pin.Name));
            }

            // Each place on the drawing: its rectangle, a link to its capture, and its pin's name.
            foreach (CollectionPinArea? area in component.PinoutAreas ?? [])
                length += area is null ? 0 : 250 + anchor + names.GetValueOrDefault(area.Pin);

            foreach (CollectionReplacement? replacement in component.Replacements ?? [])
                length += replacement is null ? 0 : 80 + CollectionRules.Encoded(replacement.Title) + CollectionRules.Encoded(replacement.Note);

            // A file's address is the server's tree's, "<public data address>/Files/<ab>/<sha256>.<ext>".
            foreach (CollectionFile? file in component.Files ?? [])
                length += file is null ? 0 : 400 + CollectionRules.Encoded(file.Name);

            // A link with no name says its address as LinkTextOf writes it - percent-escaped, one character can be nine (code
            // review, 2026-11-29: counted as the address itself, links of CJK characters wrote a page four times the bound).
            foreach (CollectionLink? link in component.Links ?? [])
            {
                length += link is null
                    ? 0
                    : 120 + CollectionRules.Encoded(link.Url) +
                      (string.IsNullOrEmpty(link.Name) ? CollectionRules.Encoded(CollectionRules.LinkTextOf(link.Url ?? string.Empty)) : CollectionRules.Encoded(link.Name));
            }

            return length;
        }

        // ###########################################################################################
        // A link as the collection's page shows it: its host and path, no scheme - "www.lemon64.com/forum/viewtopic.php?t=1".
        // The path as Uri writes it, percent-escaped.
        // ###########################################################################################
        public static string LinkTextOf(string link) =>
            Uri.TryCreate(link, UriKind.Absolute, out Uri? uri) ? (uri.Host + uri.PathAndQuery).TrimEnd('/') : link;

        // A text as the page writes it, HTML encoded.
        private static long Encoded(string? text) => string.IsNullOrEmpty(text) ? 0 : System.Net.WebUtility.HtmlEncode(text).Length;

        // A list of at most MaximumComponentListLength, each row asked `problemOf` - its first problem said.
        private static void ListProblems<T>(SaidProblems problems, string label, string what, IReadOnlyList<T?>? rows, Func<T, string?> problemOf)
            where T : class
        {
            IReadOnlyList<T?> listed = rows ?? [];

            if (listed.Count > CollectionRules.MaximumComponentListLength)
            {
                problems.Add($"{label}: a component lists at most {CollectionRules.MaximumComponentListLength} {what}.");
                return;
            }

            foreach (T? row in listed)
            {
                if ((row is null ? $"one of its {what} is empty" : problemOf(row)) is { } problem)
                {
                    problems.Add($"{label}: {problem}.");
                    return;
                }
            }
        }

        // A pin's place the page takes: a pin of 1 to MaximumPinNumber, inside its picture and of some size.
        public static bool IsPlaceOnPicture(CollectionPinArea? area) =>
            area is not null && area.Pin is >= 1 and <= CollectionRules.MaximumPinNumber && CollectionRules.IsInsidePicture(area);

        // A pin's area lies inside its picture - every number a part of it, a hair over for the rounding of the parts.
        private static bool IsInsidePicture(CollectionPinArea area)
        {
            static bool IsPart(double value) => double.IsFinite(value) && value is >= 0 and <= 1;

            return IsPart(area.X) && IsPart(area.Y) && IsPart(area.Width) && IsPart(area.Height) &&
                   area.Width > 0 && area.Height > 0 &&
                   area.X + area.Width <= 1.001 && area.Y + area.Height <= 1.001;
        }

        // "U7, pin 12" - a capture as a person names it.
        public static string WhereOf(CollectionImageEntry image)
        {
            string label = string.IsNullOrWhiteSpace(image.ComponentLabel) ? "A capture" : image.ComponentLabel.Trim();

            return string.IsNullOrWhiteSpace(image.Pin) ? label : $"{label}, pin {image.Pin.Trim()}";
        }

        // ###########################################################################################
        // Each capture's anchor on the page, in the page's order: "U7-12" - letters, digits and "-" only, made unique with
        // "-2", "-3" when two share one. The page gives each capture its own (CollectionPages), and CRT's "Copy for forum"
        // links straight to one, so a forum reply can point at pin 12 - one rule for both.
        // ###########################################################################################
        public static IReadOnlyList<string> AnchorsOf(IReadOnlyList<CollectionImageEntry> images)
        {
            var anchors = new List<string>(images.Count);
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "top" };

            // The next "-<n>" to try for each anchor - every one before it is taken, and stays so (code review, 2026-11-29: tried
            // from "-2" each time, many captures of one anchor took a square of the time).
            var nextOf = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            foreach (CollectionImageEntry image in images)
            {
                string raw = string.IsNullOrWhiteSpace(image.Pin) ? image.ComponentLabel : $"{image.ComponentLabel}-{image.Pin}";
                string anchor = string.Concat((raw ?? string.Empty).Select(c => char.IsAsciiLetterOrDigit(c) ? c : '-')).Trim('-');

                // The page's own ids are "top", "locked" and those of the comments - "comment-<id>", "comments-<anchor>" and
                // "comment-on-<anchor>": a capture's never starts so (code review, 2026-11-27: a component labelled "COMMENT",
                // pin 12, took comment #12's place, and a mail's link to that comment jumped to the capture).
                if (anchor.Length == 0 || !char.IsAsciiLetter(anchor[0]) ||
                    anchor.StartsWith("comment", StringComparison.OrdinalIgnoreCase) || string.Equals(anchor, "locked", StringComparison.OrdinalIgnoreCase))
                {
                    anchor = "capture-" + anchor;
                }

                string unique = anchor;
                int n = nextOf.GetValueOrDefault(anchor, 2);

                while (!taken.Add(unique))
                    unique = $"{anchor}-{n++}";

                nextOf[anchor] = n;
                anchors.Add(unique);
            }

            return anchors;
        }

        // The date a person reads, as CRT writes dates: "2026-November-26".
        public static string DateText(DateTimeOffset when) =>
            when.ToUniversalTime().ToString("yyyy-MMMM-d", CultureInfo.InvariantCulture);

        // A collection's page, under the site's address (the public API's address less its "/api").
        public static string PageUrl(string siteBaseUrl, string id) => $"{siteBaseUrl.TrimEnd('/')}{CollectionRoutes.PagePath}/{id}";

        private static void Required(SaidProblems problems, string? value, string what, string name)
        {
            if (string.IsNullOrWhiteSpace(value))
                problems.Add($"The collection does not say {what} it is about.");
            else
                CollectionRules.AtMost(problems, value, CollectionRules.MaximumNameLength, name);
        }

        private static void AtMost(SaidProblems problems, string? value, int limit, string what)
        {
            if (value is not null && value.Trim().Length > limit)
                problems.Add($"{what} is at most {limit} characters.");
        }

        private static string Shortened(string? text)
        {
            string value = (text ?? string.Empty).Trim();

            return value.Length <= 60 ? value : value[..57] + "...";
        }

        // ###########################################################################################
        // THE PROBLEMS SAID: the first MaximumProblemsSaid kept, the rest only counted (code-review loop, 2026-11-29, Security: the
        // list was built whole and cut after, and every message carried a component's label as sent - 300 pins of a component
        // labelled with two million characters were 1.2 GB of messages for one request). Every message names its label, pin or
        // capture Shortened.
        // ###########################################################################################
        private sealed class SaidProblems
        {
            private readonly List<string> thisSaid = [];

            private int thisMore;

            public void Add(string problem)
            {
                if (this.thisSaid.Count < CollectionRules.MaximumProblemsSaid)
                    this.thisSaid.Add(problem);
                else
                    this.thisMore++;
            }

            public IReadOnlyList<string> Said() =>
                this.thisMore == 0 ? this.thisSaid : [.. this.thisSaid, $"... and {this.thisMore} more."];
        }
    }
}
