using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // A LINK TO A DEEP CAPTURE AS IT IS REPLAYED - ITS ZOOM, ITS TIME, ITS TRIGGER, ITS SELECTION - KEPT AS A SHORT LINK OF THE COLLECTION
    // (owner request, 2026-12-08: ""Copy link" on an opened deep scan should link directly to the view (zoom level, time, selection
    // etc.) ... save that as a short-link for the collection, so the URL does not get cramped"; asked, "Short link on server"; server
    // 23.1.0, migration 0037). "Copy link" under a deep capture being replayed (CollectionReplay.js) sends the replay's view, and copies
    // the link it is answered with:
    //
    //   POST /collections/{id}/views         {recording, view} - the capture by its recording's checksum, the view as CRT.Data's
    //                                        RecordingView writes it, "selectFrom" and "selectTo" after it for a part selected.
    //                                        Answered {link}: "<site>/collections/<id>/v/<code>" - the same code for the same view.
    //   GET  /collections/{id}/v/{code}      the link: on to the page with the capture open, "?v=<code>#view.<anchor>" - or the page
    //                                        alone, its capture no longer on it.
    //   GET  /collections/{id}/views/{code}  {recording, view}, which the page's script replays the capture by.
    //
    // ANYBODY READING A PAGE MAY MAKE ONE, NO ACCOUNT - so what is kept is BOUNDED and NOTHING TYPED: the view is read by RecordingView
    // and written anew (Canonical), numbers and its own words alone, no longer than MaximumViewLength; a collection keeps at most
    // MaximumPerCollection; an internet connection makes at most MaximumPerConnectionPerDay, everybody together MaximumPerDay
    // (CollectionViewLinkGate, in memory, as the reports' gate is). Only a collection everybody sees takes one, and only for a recording it
    // shows. A form from another website is refused (AccountPages.IsFromAnotherSite), as every form here is. The links go with their
    // collection - deleted, swept, reset.
    // ###########################################################################################
    public static class CollectionViewLinks
    {
        public const int CodeLength = 8;

        // No "l", "o", "0" or "1" - a link read aloud or typed from a forum post is not misread.
        private const string CodeLetters = "abcdefghijkmnpqrstuvwxyz23456789";

        // Far more than any view CRT writes (some 140 characters with a pulse and a selection), and what the column holds.
        public const int MaximumViewLength = 400;

        public const int MaximumPerCollection = 500;

        public const int MaximumPerConnectionPerDay = 200;

        public const int MaximumPerDay = 5_000;

        // How far a selection may reach from the trigger - RecordingView's own bound on a moment.
        private const double MostSeconds = 1e5;

        public static string NewCode() =>
            string.Create(CollectionViewLinks.CodeLength, 0, (span, _) =>
            {
                for (int i = 0; i < span.Length; i++)
                    span[i] = CollectionViewLinks.CodeLetters[RandomNumberGenerator.GetInt32(CollectionViewLinks.CodeLetters.Length)];
            });

        public static bool IsCode(string? code) =>
            code is { Length: CollectionViewLinks.CodeLength } && code.All(c => CollectionViewLinks.CodeLetters.Contains(c, StringComparison.Ordinal));

        // ###########################################################################################
        // The view as it is kept and handed back: RecordingView read and written anew - and "selectFrom; selectTo", the part of its time
        // selected, when both are numbers, from before to, no further than a moment may be. Null for what is no view, or is too long.
        // ###########################################################################################
        public static string? Canonical(string? view)
        {
            if (view is null || view.Length > CollectionViewLinks.MaximumViewLength || RecordingView.TryRead(view) is not { } read)
                return null;

            string text = read.ToText();
            double? from = CollectionViewLinks.NumberOf(view, "selectFrom"), to = CollectionViewLinks.NumberOf(view, "selectTo");

            if (from is double start && to is double end && start < end &&
                Math.Abs(start) <= CollectionViewLinks.MostSeconds && Math.Abs(end) <= CollectionViewLinks.MostSeconds)
            {
                text += $"; selectFrom={start.ToString("R", CultureInfo.InvariantCulture)}; selectTo={end.ToString("R", CultureInfo.InvariantCulture)}";
            }

            return text.Length <= CollectionViewLinks.MaximumViewLength ? text : null;
        }

        // The view's checksum - what tells two links of a capture apart in the database (one view, one link).
        public static string HashOf(string canonicalView) =>
            Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(canonicalView)));

        // The link as copied: "<site>/collections/<id>/v/<code>".
        public static string LinkOf(string siteBaseUrl, string id, string code) => $"{CollectionRules.PageUrl(siteBaseUrl, id)}/v/{code}";

        // Where the link goes: the page with `anchor`'s capture open, the link's code with it for the script - or the page alone.
        public static string TargetOf(string siteBaseUrl, string id, string code, string? anchor) =>
            anchor is null
                ? CollectionPages.PagePath(siteBaseUrl, id)
                : $"{CollectionPages.PagePath(siteBaseUrl, id)}?v={code}#{CollectionPages.ViewerId(anchor)}";

        // A number the view names - null where it names none, or names it as no finite number.
        private static double? NumberOf(string view, string name)
        {
            foreach (string part in view.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            {
                string[] sides = part.Split('=', 2, StringSplitOptions.TrimEntries);

                if (sides.Length == 2 && sides[0].Equals(name, StringComparison.OrdinalIgnoreCase))
                {
                    return double.TryParse(sides[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && double.IsFinite(value)
                        ? value
                        : null;
                }
            }

            return null;
        }

        // ###########################################################################################
        // "Copy link" under a deep capture being replayed: the link to its view - an existing one for the same view - or why not.
        // ###########################################################################################
        public static async Task<CollectionViewLinkOutcome> MakeAsync(
            string id,
            CollectionViewLinkRequest? request,
            string? connection,
            CollectionViewLinkGate gate,
            ICollectionStore store,
            DateTimeOffset now,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(gate);
            ArgumentNullException.ThrowIfNull(store);

            string? recording = request?.Recording?.Trim().ToLowerInvariant();
            string? view = CollectionViewLinks.Canonical(request?.View);

            if (recording is null || !DataTreeLayout.IsSha256(recording) || view is null)
                return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.Invalid);

            // Only a collection everybody sees, and one of its deep captures.
            ShownCollection? shown = await CollectionFlows.FindShownToAsync(id, viewer: null, store, now, cancellationToken);

            if (shown is null || shown.IsWithheld || shown.IsOffline ||
                !shown.Collection.Images.Any(image => string.Equals(image.Entry.RecordingSha256, recording, StringComparison.OrdinalIgnoreCase)))
            {
                return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.NotFound);
            }

            // The link the very view has already stores nothing: it is answered whatever is left of the day's allowance (code review
            // loop, round 2, Security - once everybody's was spent, every reader was refused the links that were there).
            string viewHash = CollectionViewLinks.HashOf(view);

            if (await store.FindViewLinkCodeAsync(shown.Collection.Id, recording, viewHash, cancellationToken) is { } existing)
                return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.Made, existing);

            if (!gate.TryTake(connection, now))
                return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.NoMoreToday);

            // A code drawn that another link has is drawn again - 32^8 codes make that rare beyond counting.
            for (int attempt = 0; attempt < 5; attempt++)
            {
                CollectionViewLinkSave saved = await store.SaveViewLinkAsync(
                    shown.Collection.Id, recording, view, viewHash, CollectionViewLinks.NewCode(), now, cancellationToken);

                if (saved.Code is { } code)
                {
                    // Made by another reader since it was looked for: it stores nothing new, so none of the day's allowance is spent
                    // (code review loop, 2026-12-09 - the allowance bounds what is stored).
                    if (saved.Existing)
                        gate.GiveBack(connection, now);

                    return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.Made, code);
                }

                if (saved.Full)
                {
                    gate.GiveBack(connection, now);
                    return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.Full);
                }

                if (saved.Gone)
                {
                    gate.GiveBack(connection, now);
                    return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.NotFound);
                }
            }

            gate.GiveBack(connection, now);
            return new CollectionViewLinkOutcome(CollectionViewLinkVerdict.NotFound);
        }

        // ###########################################################################################
        // The link `code` of collection `id` as everybody sees it: its view, and the anchor of the capture it shows - null for that when
        // the collection shows the recording no more. Null for no such link, or a collection nobody but the administrator sees.
        // ###########################################################################################
        public static async Task<(CollectionViewLinkTarget Target, string? Anchor)?> FindAsync(
            string id,
            string? code,
            ICollectionStore store,
            DateTimeOffset now,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(store);

            if (!CollectionViewLinks.IsCode(code))
                return null;

            ShownCollection? shown = await CollectionFlows.FindShownToAsync(id, viewer: null, store, now, cancellationToken);

            if (shown is null || shown.IsWithheld || shown.IsOffline ||
                await store.FindViewLinkAsync(shown.Collection.Id, code!, cancellationToken) is not { } link)
            {
                return null;
            }

            IReadOnlyList<CollectionImageEntry> images = shown.Collection.Images.Select(image => image.Entry).ToList();
            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(images);
            int index = images.ToList().FindIndex(image => string.Equals(image.RecordingSha256, link.Recording, StringComparison.OrdinalIgnoreCase));

            return (link, index < 0 ? null : anchors[index]);
        }
    }

    // What "Copy link" sends: the deep capture by its recording's checksum, and the replay's view.
    public sealed record CollectionViewLinkRequest(string? Recording, string? View);

    // The link made - "<site>/collections/<id>/v/<code>".
    public sealed record CollectionViewLinkAnswer(string Link);

    // A link's capture, by its recording's checksum, and its view - what the page's script replays it by.
    public sealed record CollectionViewLinkTarget(string Recording, string View);

    // What saving a link came to: its code - the one the very view had already, `Existing`, so nothing was stored; or none, the
    // collection keeping as many as it may (Full), deleted (Gone), or the code drawn taken (neither - draw another).
    public readonly record struct CollectionViewLinkSave(string? Code, bool Full = false, bool Gone = false, bool Existing = false);

    public enum CollectionViewLinkVerdict
    {
        Made,
        Invalid,
        NotFound,
        Full,
        NoMoreToday
    }

    public sealed record CollectionViewLinkOutcome(CollectionViewLinkVerdict Verdict, string? Code = null);

    // ###########################################################################################
    // HOW MANY LINKS ARE MADE A DAY (CollectionViewLinks): MaximumPerConnectionPerDay from one internet connection (CollectionFlows
    // .ConnectionOf - an IPv4 address, an IPv6 /56), MaximumPerDay from everybody together. In memory, as the reports' gate - a restart
    // forgets the day, which the bound per collection outlasts.
    // ###########################################################################################
    public sealed class CollectionViewLinkGate
    {
        private static readonly TimeSpan Day = TimeSpan.FromDays(1);

        private readonly Lock thisLock = new();

        private readonly Dictionary<string, List<DateTimeOffset>> thisByConnection = new(StringComparer.Ordinal);

        private readonly List<DateTimeOffset> thisAll = [];

        public bool TryTake(string? connection, DateTimeOffset now)
        {
            lock (this.thisLock)
            {
                this.ForgetBefore(now - CollectionViewLinkGate.Day);

                string from = connection ?? CollectionFlows.UnknownConnection;

                if (!this.thisByConnection.TryGetValue(from, out List<DateTimeOffset>? made))
                    this.thisByConnection[from] = made = [];

                if (made.Count >= CollectionViewLinks.MaximumPerConnectionPerDay || this.thisAll.Count >= CollectionViewLinks.MaximumPerDay)
                    return false;

                made.Add(now);
                this.thisAll.Add(now);
                return true;
            }
        }

        // No link was made for the one TryTake let through at `now`: not counted.
        public void GiveBack(string? connection, DateTimeOffset now)
        {
            lock (this.thisLock)
            {
                if (this.thisByConnection.TryGetValue(connection ?? CollectionFlows.UnknownConnection, out List<DateTimeOffset>? made))
                    made.Remove(now);

                this.thisAll.Remove(now);
            }
        }

        private void ForgetBefore(DateTimeOffset before)
        {
            foreach (string connection in this.thisByConnection.Keys.ToList())
            {
                List<DateTimeOffset> made = this.thisByConnection[connection];
                made.RemoveAll(when => when <= before);

                if (made.Count == 0)
                    this.thisByConnection.Remove(connection);
            }

            this.thisAll.RemoveAll(when => when <= before);
        }
    }
}
