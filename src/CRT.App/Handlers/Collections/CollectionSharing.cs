using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Handlers.DataHandling;

namespace Handlers.Collections
{
    // ###########################################################################################
    // A COLLECTION AS IT IS SHARED (2026-11-26) - pure: what CRT sends the server (CollectionContract's request), the order its
    // captures are shown in, whether it changed since it was shared, and what "Copy link" puts on the clipboard.
    // ###########################################################################################
    public static class CollectionSharing
    {
        // ###########################################################################################
        // THE PAGE'S ORDER: by component (as every list of labels CRT shows - U2 before U10), then by pin, then as taken.
        // ###########################################################################################
        public static IReadOnlyList<LocalCapture> InPageOrder(IEnumerable<LocalCapture> captures) =>
            captures
                .OrderBy(capture => capture.ComponentLabel, NaturalLabelComparer.Instance)
                .ThenBy(capture => capture.Pin ?? string.Empty, NaturalLabelComparer.Instance)
                .ThenBy(capture => capture.CapturedUtc)
                .ToList();

        // ###########################################################################################
        // A capture's settings as the collection window lists them, THE VALUES BOLD (owner request, 2026-11-29: "do bold the values
        // for "T/DIV" + "V/DIV" + "Trigger level"") - "T/DIV <b>50µs</b> | V/DIV <b>2V</b> | Trigger level <b>1V</b> | Expected
        // reading: <b>Pulsing</b>", marked for BoldRuns; one not read back says so, plain. (It began "This capture:" until then,
        // from when the board's baseline stood beside it.)
        // ###########################################################################################
        public static string SettingsMarked(LocalCapture capture)
        {
            ArgumentNullException.ThrowIfNull(capture);

            static string Value(string? value) => value is null ? "not read" : $"<b>{MicroSign.Shown(value)}</b>";

            return $"T/DIV {Value(capture.TimePerDivision)} | V/DIV {Value(capture.VoltsPerDivision)} | Trigger level {Value(capture.TriggerLevel)}" +
                   (capture.ExpectedReading is { } reading ? $" | Expected reading: <b>{reading}</b>" : string.Empty);
        }

        // ###########################################################################################
        // Its component as CRT names a component's page, and as its page says it under the capture seen large (CollectionPages
        // .ComponentLineOf): "Component: <b>U21</b> | <b>VIC-II</b> | <b>8566</b>" - its label alone for a capture taken before CRT
        // kept its component's facts (2026-11-27). Marked for BoldRuns.
        // ###########################################################################################
        public static string ComponentLineOf(LocalCapture capture)
        {
            ArgumentNullException.ThrowIfNull(capture);

            string[] parts = (capture.Component?.Title ?? string.Empty)
                .Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

            return "Component: " + string.Join(" | ", (parts.Length > 0 ? parts : [capture.ComponentLabel.Trim()]).Select(part => $"<b>{part}</b>"));
        }

        // ###########################################################################################
        // When the server is to delete it, sent with EVERY share: the "Delete in" chosen, counted from `now` (owner decision,
        // 2026-11-27: "every time the user shares it again, it resets its time, so it will be for another year or another month
        // etc."). The date kept is only what the last share sent.
        // ###########################################################################################
        public static DateTimeOffset DeleteAtFor(LocalCollection collection, DateTimeOffset now) =>
            CollectionRules.DeleteAt(now, collection.Lifetime);

        // ###########################################################################################
        // The request that shares the collection as it is now - every capture, in the page's order, and what CRT's component
        // info window said of each component captured: the latest capture's word of it (a component captured again later, its
        // data changed meanwhile, is told as it was then).
        // ###########################################################################################
        public static CollectionContentRequest RequestOf(LocalCollection collection, DateTimeOffset deleteAtUtc)
        {
            ArgumentNullException.ThrowIfNull(collection);

            IReadOnlyList<LocalCapture> captures = CollectionSharing.InPageOrder(collection.Captures);

            List<CollectionComponent> components = captures
                .Where(capture => capture.Component is not null)
                .OrderBy(capture => capture.CapturedUtc)
                .GroupBy(capture => capture.ComponentLabel.Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(group => CollectionSharing.WithAreasEveryPictureHas(group.Last().Component! with { Label = group.Key }, captures))
                .OrderBy(component => component.Label, NaturalLabelComparer.Instance)
                .ToList();

            components = CollectionSharing.WithFilesTheCollectionMayList(components);

            // The oscilloscopes they were taken with, each once, as first taken (owner request, 2026-11-28) - a few at most. One
            // named "Rigol DS2202A" by a capture kept before 2026-11-29 and "Rigol | DS2202A" since is ONE (code review,
            // 2026-11-29: the page named it twice), told by its "|" spelling, which the page shows each part bold.
            List<string> oscilloscopes = captures
                .OrderBy(capture => capture.CapturedUtc)
                .Select(capture => capture.Oscilloscope?.Trim())
                .OfType<string>()
                .Where(name => name.Length > 0)
                .GroupBy(CollectionSharing.OscilloscopeKeyOf, StringComparer.OrdinalIgnoreCase)
                .Select(group => group.FirstOrDefault(name => name.Contains('|', StringComparison.Ordinal)) ?? group.First())
                .Take(CollectionRules.MaximumOscilloscopes)
                .ToList();

            // The internet posts only while they are to be listed on the page (LocalCollection.ListPostsOnPage) - unchecked, the page
            // lists none, and a change of the checkbox is a change since it was shared, as the request is what is compared.
            return new(
                collection.HardwareName,
                collection.BoardName,
                collection.Region,
                collection.Title,
                collection.Description,
                collection.ListPostsOnPage ? collection.ForumLinks : [],
                deleteAtUtc,
                captures.Select(CollectionSharing.EntryOf).ToList(),
                components.Count == 0 ? null : components,
                oscilloscopes.Count == 0 ? null : oscilloscopes);
        }

        // ###########################################################################################
        // WHERE A COMPONENT'S PINS ARE ON ITS DRAWING ONLY WHEN THAT IS SO ON EVERY ONE OF ITS PINOUT PICTURES (code review,
        // 2026-11-29): the page lays the component's places over each capture's OWN pinout picture, and the component is told as its
        // latest capture saw it - so a capture whose picture was drawn otherwise (one from before CRT sent the places, a drawing of
        // another region, the enlarged pictures of 2026-11-27 and 28) got places that missed its pins, and a click there opened
        // another pin. Each capture keeps the places of its own drawing (its Component), so the places go only when every capture
        // of the component with a picture has the same, a hair of rounding aside; else none, and the pictures are shown alone.
        // ###########################################################################################
        private static CollectionComponent WithAreasEveryPictureHas(CollectionComponent component, IReadOnlyList<LocalCapture> captures)
        {
            if (component.PinoutAreas is not { Count: > 0 } areas)
                return component;

            // A capture kept from before a rule came (code review, 2026-11-29: a sliver of an area rounded to nothing, which the
            // server refuses) is never one that holds the whole collection back for good: places the server would refuse go.
            if (!areas.All(CollectionRules.IsPlaceOnPicture))
                return component with { PinoutAreas = null };

            bool everyPicture = captures
                .Where(capture => capture.PinoutSha256 is not null &&
                                  string.Equals(capture.ComponentLabel.Trim(), component.Label, StringComparison.OrdinalIgnoreCase))
                .All(capture => CollectionSharing.SamePlaces(capture.Component?.PinoutAreas, areas));

            return everyPicture ? component : component with { PinoutAreas = null };
        }

        // ###########################################################################################
        // At most CollectionRules.MaximumFilesPerCollection different files, in the components' order - the rest left off the page,
        // never the share refused for them (code review, 2026-11-29: each component is cut to its own limit as it is captured, but
        // nothing cut the collection's whole). The same bytes listed again are no other file.
        // ###########################################################################################
        private static List<CollectionComponent> WithFilesTheCollectionMayList(List<CollectionComponent> components)
        {
            var listed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var kept = new List<CollectionComponent>(components.Count);

            foreach (CollectionComponent component in components)
            {
                if (component.Files is not { Count: > 0 } files)
                {
                    kept.Add(component);
                    continue;
                }

                List<CollectionFile> mayList = files
                    .Where(file => listed.Contains(file.Sha256) || (listed.Count < CollectionRules.MaximumFilesPerCollection && listed.Add(file.Sha256)))
                    .ToList();

                kept.Add(mayList.Count == files.Count ? component : component with { Files = mayList.Count == 0 ? null : mayList });
            }

            return kept;
        }

        private static bool SamePlaces(IReadOnlyList<CollectionPinArea>? these, IReadOnlyList<CollectionPinArea> those)
        {
            static bool Near(double one, double other) => Math.Abs(one - other) <= 0.002;

            return these is not null && these.Count == those.Count &&
                   these.Zip(those).All(pair => pair.First.Pin == pair.Second.Pin &&
                                                Near(pair.First.X, pair.Second.X) && Near(pair.First.Y, pair.Second.Y) &&
                                                Near(pair.First.Width, pair.Second.Width) && Near(pair.First.Height, pair.Second.Height));
        }

        // ###########################################################################################
        // An oscilloscope's name as CRT named it before 2026-11-29 - its model alone when that starts with its vendor's name, else
        // the two - less its separators: "Rigol | DS2202A", "Rigol DS2202A" and "Rigol-DS2202A" are "Rigol DS2202A", "Pico |
        // PicoScope 2204A" and "PicoScope 2204A" are "PicoScope 2204A" (code review, 2026-11-29: the page named one twice).
        // ###########################################################################################
        private static string OscilloscopeKeyOf(string name)
        {
            string[] parts = name.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            string named = parts.Length == 2 && parts[1].StartsWith(parts[0], StringComparison.OrdinalIgnoreCase) ? parts[1] : string.Join(" ", parts);

            return string.Join(" ", named.Split([' ', '-', '_'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
        }

        public static CollectionImageEntry EntryOf(LocalCapture capture) =>
            new(
                capture.Sha256,
                capture.ComponentLabel,
                capture.Pin,
                capture.SignalName,
                capture.ExpectedReading,
                capture.TimePerDivision,
                capture.VoltsPerDivision,
                capture.TriggerLevel,
                capture.Caption,
                capture.CapturedUtc,
                capture.PinoutSha256,
                capture.Headline,
                capture.IsDeep ? capture.RecordingSha256 : null,
                capture.IsDeep ? capture.RecordingView : null);

        // ###########################################################################################
        // What was shared, as a checksum of the request - the same collection is the same checksum, so a change since it was
        // shared is told by comparing (HasChangesNotShared).
        // ###########################################################################################
        public static string ContentHash(CollectionContentRequest request) =>
            Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(JsonSerializer.Serialize(request, ReviewApiContract.WireSettings))));

        // Shared, and changed since - "Share" sends the change.
        public static bool HasChangesNotShared(LocalCollection collection) =>
            collection.IsShared &&
            collection.DeleteAtUtc is { } deleteAt &&
            !string.Equals(
                CollectionSharing.ContentHash(CollectionSharing.RequestOf(collection, deleteAt)),
                collection.SharedContentHash,
                StringComparison.Ordinal);

        // A collection as a line of the component info window's drop-down list.
        public static string LineOf(LocalCollection collection) =>
            $"{CollectionSharing.NameOf(collection)} ({collection.Captures.Count} capture{(collection.Captures.Count == 1 ? string.Empty : "s")})";

        public static string NameOf(LocalCollection collection) =>
            string.IsNullOrWhiteSpace(collection.Title) ? "Untitled collection" : collection.Title.Trim();

        // A new collection's title, until the owner types one: the component it was started from and the day.
        public static string DefaultTitle(string componentLabel, DateTimeOffset now) =>
            $"{componentLabel} captures, {CollectionRules.DateText(now)}";

        // ###########################################################################################
        // "COPY LINK": the link with a line saying what it is, in the format picked (owner decision, 2026-11-28 - by format, never
        // a button per forum; CRT.Data's CollectionLinkFormats): its title as the link's words and the line after it, or - a plain
        // link - the title and the line, then the address. ("Copy for forum" and "Copy for Reddit" until then.) The line names no
        // CRT (owner request, 2026-11-29: ", shared with Classic Repair Toolbox" - "this sounds like advertising, and I do not like
        // that"); the page says where it comes from.
        // ###########################################################################################
        public static string ForumText(LocalCollection collection, CollectionLinkFormat format)
        {
            ArgumentNullException.ThrowIfNull(collection);

            if (collection.PageUrl is not { } url)
                return string.Empty;

            string about = new StringBuilder()
                .Append($" - {collection.Captures.Count} oscilloscope capture{(collection.Captures.Count == 1 ? string.Empty : "s")} of ")
                .Append($"{collection.HardwareName} {collection.BoardName}")
                .Append(collection.Region is { } region ? $" ({region})" : string.Empty)
                .ToString();

            return format switch
            {
                CollectionLinkFormat.Plain => CollectionLinkFormats.Write(format, url, CollectionSharing.NameOf(collection) + about),

                // The line after the link is HTML too - a board's name with "&" in it stays a character.
                CollectionLinkFormat.Html => CollectionLinkFormats.Write(format, url, CollectionSharing.NameOf(collection)) + System.Net.WebUtility.HtmlEncode(about),
                _ => CollectionLinkFormats.Write(format, url, CollectionSharing.NameOf(collection)) + about
            };
        }

        // ###########################################################################################
        // A CAPTURE AS A WORKLOG'S PHOTO'S COMMENT (owner decision, 2026-11-27: a collection attached to a worklog is "A copy of its
        // captures"): where it was taken, the oscilloscope's settings, what it should read and the note typed on it - written as
        // a note with formatting (RichNote), the names plain and the values bold, as the capture window's large picture writes
        // settings (ComponentPaneWording.RunSettingsNamed). A character the format reads stays a character (RichNote.Serialize).
        // ###########################################################################################
        public static string WorklogCommentOf(LocalCapture capture)
        {
            ArgumentNullException.ThrowIfNull(capture);

            var text = new StringBuilder();
            var styles = new List<RichNoteStyle>();

            void Line(params (string Text, bool Bold)[] parts)
            {
                if (text.Length > 0)
                {
                    text.Append('\n');
                    styles.Add(RichNoteStyle.None);
                }

                foreach ((string words, bool bold) in parts)
                {
                    text.Append(words);
                    styles.AddRange(Enumerable.Repeat(bold ? RichNoteStyle.Bold : RichNoteStyle.None, words.Length));
                }
            }

            string where = CollectionRules.WhereOf(CollectionSharing.EntryOf(capture));

            // Its own headline first, as its page heads it (owner request, 2026-11-29).
            if (!string.IsNullOrWhiteSpace(capture.Headline))
                Line((capture.Headline.Trim(), true));

            Line((where, true), (capture.SignalName is { } signal ? $" - {signal}" : string.Empty, false));
            Line(CollectionSharing.SettingsRuns("This capture", capture.TimePerDivision, capture.VoltsPerDivision, capture.TriggerLevel));

            if (capture.ExpectedReading is { } reading)
                Line(("Expected reading: ", false), (reading, true));

            if (capture.Caption is { } caption)
            {
                foreach (string line in caption.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n'))
                    Line((line, false));
            }

            return RichNote.Serialize(new RichNoteText(text.ToString(), styles));
        }

        // "This capture: T/DIV **50µs** | V/DIV **2V** | Trigger level **1V**" - a setting not read said so, plain.
        private static (string Text, bool Bold)[] SettingsRuns(string whose, string? timePerDivision, string? voltsPerDivision, string? triggerLevel) =>
        [
            ($"{whose}: T/DIV ", false), (timePerDivision is null ? "not read" : MicroSign.Shown(timePerDivision), timePerDivision is not null),
            (" | V/DIV ", false), (voltsPerDivision is null ? "not read" : MicroSign.Shown(voltsPerDivision), voltsPerDivision is not null),
            (" | Trigger level ", false), (triggerLevel ?? "not read", triggerLevel is not null)
        ];
    }
}
