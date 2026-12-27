using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // Where shared oscilloscope collections are kept (migrations 0025-0035, CollectionFlows). MySqlCollectionStore is the
    // database; the tests use a fake. The pictures' bytes are CollectionFiles', on disk.
    //
    // Since server 17.0.0 a collection is owned by the HASH OF ITS KEY (owner decision, 2026-11-28: no accounts for everybody;
    // migration 0031) and counted by the internet connection it came from - see CollectionRules.IsOwnerKey.
    // ###########################################################################################
    public interface ICollectionStore
    {
        // A collection with its captures - deleted or not - or null when there is none of that id.
        Task<CollectionRecord?> FindAsync(string id, CancellationToken cancellationToken = default);

        // The same, its Images only the rows showing the picture or recording `sha256` names (CollectionFileOfCapture.Shows; none when it
        // shows no such one) - what a
        // picture's every request asks (code review, 2026-11-27: each read every capture of the collection, 300 rows a picture
        // on a page of 300).
        Task<CollectionRecord?> FindWithImageAsync(string id, string sha256, CancellationToken cancellationToken = default);

        // How many collections were first shared from `connection` since `sinceUtc`, deleted ones too - the day's limit.
        Task<int> CountCreatedSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default);

        // How many collections were first shared since `sinceUtc` from everybody together, deleted ones too - everybody's day
        // (CollectionFlows.MaximumNewCollectionsPerDayFromEverybody).
        Task<int> CountAllCreatedSinceAsync(DateTimeOffset sinceUtc, CancellationToken cancellationToken = default);

        // Forgets the connection of every collection first shared, and every upload first made, at or before `beforeUtc` - the
        // day's limits need it no longer (CollectionFlows.ConnectionKept).
        Task ForgetConnectionsAsync(DateTimeOffset beforeUtc, CancellationToken cancellationToken = default);

        // Stores a new collection and its captures. False when the id is taken (CollectionFlows draws another).
        Task<bool> AddAsync(CollectionRecord collection, CancellationToken cancellationToken = default);

        // The collection not deleted that the key `ownerKeyHash` owns - a first share sent again, its answer lost the first
        // time. Null when there is none.
        Task<CollectionRecord?> FindLiveByOwnerAsync(string ownerKeyHash, CancellationToken cancellationToken = default);

        // Replaces a collection's words, date and captures - only while it is not deleted; false when it is (deleted
        // meanwhile). A collection whose sharing was stopped is shared again by it (unshared_utc cleared) - "Share" brings the
        // page back under its link.
        Task<bool> ReplaceContentAsync(CollectionRecord collection, CancellationToken cancellationToken = default);

        // Stops sharing a collection (`unsharedUtc` set - its page offline) or shares it again (null), its captures kept either
        // way (migration 0028). False when it is deleted.
        Task<bool> SetUnsharedAsync(string id, DateTimeOffset? unsharedUtc, CancellationToken cancellationToken = default);

        // Takes one capture off a collection (server 16.1.0) - its deletion date, its sharing, its words and its other captures
        // left as they are; updated_utc set to `whenUtc`. True also when the capture was not on it; false when it is deleted.
        Task<bool> RemoveImageAsync(string id, string sha256, DateTimeOffset whenUtc, CancellationToken cancellationToken = default);

        // Deletes a collection: its captures' rows go, its words are emptied, and the row stays so the page can say when it
        // went - its view links go too (migration 0037). False when it was deleted already.
        Task<bool> MarkDeletedAsync(string id, string reason, DateTimeOffset whenUtc, CancellationToken cancellationToken = default);

        // ###########################################################################################
        // A LINK TO A DEEP CAPTURE'S VIEW (CollectionViewLinks, migration 0037): the code of the link of collection `id`'s recording
        // `recordingSha256` shown by `view` (canonical, `viewHash` its checksum) - the one it has, else a new one, `newCode`, kept at
        // `whenUtc`. No code when `newCode` is another link's (drawn again), when the collection keeps as many as it may (Full) or
        // when it is deleted (Gone).
        // ###########################################################################################
        Task<CollectionViewLinkSave> SaveViewLinkAsync(
            string id, string recordingSha256, string view, string viewHash, string newCode, DateTimeOffset whenUtc, CancellationToken cancellationToken = default);

        // The link `code` of collection `id` - null for none.
        Task<CollectionViewLinkTarget?> FindViewLinkAsync(string id, string code, CancellationToken cancellationToken = default);

        // The code of the link collection `id`'s recording `recordingSha256` shown by the view of checksum `viewHash` has already - null
        // for none. Asked before the day's allowance is: a link the view has stores nothing (code review loop, round 2).
        Task<string?> FindViewLinkCodeAsync(string id, string recordingSha256, string viewHash, CancellationToken cancellationToken = default);

        // ###########################################################################################
        // The administrator deletes a collection FOR GOOD (migration 0035; owner request, 2026-11-30): deleted as MarkDeletedAsync
        // deletes it - reason "administrator" - and, as one step with it, its key marked (resharing_blocked_utc) and every
        // capture it shows - a deep capture's recording too - listed among the blocked captures, never their pinout drawings. False
        // when it was deleted already.
        // ###########################################################################################
        Task<bool> MarkDeletedForGoodAsync(string id, DateTimeOffset whenUtc, CancellationToken cancellationToken = default);

        // Those of `sha256s` that a collection deleted for good showed - none may be shown again.
        Task<IReadOnlyCollection<string>> FindBlockedCapturesAsync(IReadOnlyCollection<string> sha256s, CancellationToken cancellationToken = default);

        // Whether the key `ownerKeyHash` owned a collection deleted for good - it may make none again.
        Task<bool> IsOwnerBlockedAsync(string ownerKeyHash, CancellationToken cancellationToken = default);

        // The ids of the collections whose time is up at `nowUtc` and that are not deleted yet.
        Task<IReadOnlyList<string>> ListExpiredAsync(DateTimeOffset nowUtc, CancellationToken cancellationToken = default);

        // The collections not deleted and whose time is not up at `nowUtc`, newest first, `count` after the first `skip` - without
        // their captures (ImageCount says how many) - the administrator's list on the website, a page of it.
        Task<IReadOnlyList<CollectionRecord>> ListAllLiveAsync(DateTimeOffset nowUtc, int skip, int count, CancellationToken cancellationToken = default);

        // Counts one view of a collection's page (migration 0034) - nothing for one deleted.
        Task CountViewAsync(string id, CancellationToken cancellationToken = default);

        // Every collection ever shared, counted - the live ones at `nowUtc`, those deleted (one whose time is up counted as
        // deleted, as it is gone from that moment), the captures the live ones show and every page view.
        Task<CollectionTotals> CountTotalsAsync(DateTimeOffset nowUtc, CancellationToken cancellationToken = default);

        // How many collections were first shared on each UTC day from `fromDay` on, deleted ones too - only the days with any.
        Task<IReadOnlyList<CollectionsOnDay>> CountCreatedPerDayAsync(DateOnly fromDay, CancellationToken cancellationToken = default);

        // ---------------------------------------------------------------------------------------
        // Uploads: which key sent which picture, from which connection.
        // ---------------------------------------------------------------------------------------

        // The key's uploads among `sha256s`, by checksum.
        Task<IReadOnlyDictionary<string, CollectionUploadRecord>> FindUploadsAsync(string ownerKeyHash, IReadOnlyCollection<string> sha256s, CancellationToken cancellationToken = default);

        // Records an upload - or, for a picture the key sent before, moves that upload's time to this one's (never back), so the
        // sweep's day counts from the last send.
        Task AddUploadAsync(CollectionUploadRecord upload, CancellationToken cancellationToken = default);

        // How many pictures were first uploaded from `connection` since `sinceUtc` - the day's limit. A picture its key sends
        // again counts by its FIRST upload (migration 0032's first_uploaded_utc), never again.
        Task<int> CountUploadsSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default);

        // The bytes of those uploads - the day's limit of bytes (CollectionRules.MaximumUploadBytesPerDay).
        Task<long> UploadedBytesSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default);

        // The bytes of the pictures the server first stored since `sinceUtc`, from everybody together, EACH PICTURE ONCE whatever
        // keys sent it (by its first upload) - everybody's day (CollectionFlows.MaximumUploadBytesPerDayFromEverybody).
        Task<long> NewlyStoredBytesSinceAsync(DateTimeOffset sinceUtc, CancellationToken cancellationToken = default);

        // The bytes the pictures take all together, each picture once (CollectionsMaxStoredBytes).
        Task<long> StoredBytesAsync(CancellationToken cancellationToken = default);

        // Deletes every upload made before `uploadedBeforeUtc` that no collection of its owner shows any more (deleted ones show
        // none) - its key's, or for an upload from before server 17.0.0 its account's - and answers the checksums no upload is
        // left of: the pictures whose bytes can go.
        Task<IReadOnlyList<string>> DeleteUnusedUploadsAsync(DateTimeOffset uploadedBeforeUtc, CancellationToken cancellationToken = default);

        // Whether any upload of the picture is kept now - asked again right before its bytes are deleted, as another key may
        // have sent the same picture since DeleteUnusedUploadsAsync answered.
        Task<bool> IsUploadedAsync(string sha256, CancellationToken cancellationToken = default);
    }

    public static class CollectionDeletedReasons
    {
        public const string Expired = "expired";

        public const string Owner = "owner";

        public const string Administrator = "administrator";
    }

    // ###########################################################################################
    // A collection as kept. The images are the contract's own entries with the picture's size (from its upload).
    // `OwnerKeyHash`: the hash of the key that owns it (null for one shared with an account before server 17.0.0, which nobody
    // owns any more). `Connection`: the internet connection it was first shared from (the day's limit).
    // `UnsharedUtc`: when its owner stopped sharing it - its page offline until "Share" brings it back (migration 0028).
    // `Components`: what CRT's component info window said of each component captured (migration 0029).
    // `Oscilloscopes`: the oscilloscopes the captures were taken with, each once (migration 0030).
    // `ViewCount`: how often its page was shown to anybody but the administrator (migration 0034).
    // `ResharingBlockedUtc`: when the administrator deleted it for good - its key and captures may not be shared again
    // (migration 0035).
    // ###########################################################################################
    public sealed record CollectionRecord(
        string Id,
        string? OwnerKeyHash,
        string HardwareName,
        string BoardName,
        string? Region,
        string? Title,
        string? Description,
        IReadOnlyList<string> ForumLinks,
        DateTimeOffset CreatedUtc,
        DateTimeOffset UpdatedUtc,
        DateTimeOffset DeleteAtUtc,
        DateTimeOffset? DeletedUtc,
        string? DeletedReason,
        IReadOnlyList<CollectionImageRecord> Images,
        int ImageCount,
        string? Connection = null,
        DateTimeOffset? UnsharedUtc = null,
        IReadOnlyList<CollectionComponent>? Components = null,
        IReadOnlyList<string>? Oscilloscopes = null,
        long ViewCount = 0,
        DateTimeOffset? ResharingBlockedUtc = null)
    {
        public bool IsDeleted => this.DeletedUtc is not null;

        public bool IsResharingBlocked => this.ResharingBlockedUtc is not null;

        public bool IsSharingStopped => this.UnsharedUtc is not null;

        // The facts of the component a capture is of, or null.
        public CollectionComponent? ComponentOf(CollectionImageEntry image) =>
            this.Components?.FirstOrDefault(component => string.Equals(component.Label, image.ComponentLabel, StringComparison.OrdinalIgnoreCase));
    }

    public sealed record CollectionImageRecord(CollectionImageEntry Entry, int Width, int Height);

    public static class CollectionFileOfCapture
    {
        // Whether the capture shows the file of that checksum: its picture, its pinout drawing (server 16.0.0) or its recording (21.1.0).
        public static bool Shows(this CollectionImageEntry entry, string sha256)
        {
            ArgumentNullException.ThrowIfNull(entry);

            return entry.Sha256 == sha256 || entry.PinoutSha256 == sha256 || entry.RecordingSha256 == sha256;
        }
    }

    // ###########################################################################################
    // Every collection ever shared, counted (ICollectionStore.CountTotalsAsync): `All` of them, `Active` - not deleted and their
    // time not up - of which `NotShared` have their sharing stopped, and the deleted ones by why: their time up (`Expired`, the
    // ones the hourly sweep has not marked yet too), deleted by whoever shared them (`ByOwner`) or by the administrator
    // (`ByAdministrator`). `Captures`: what the active ones show. `Views`: every page view of every collection, deleted ones too.
    // ###########################################################################################
    public sealed record CollectionTotals(
        int All,
        int Active,
        int NotShared,
        int Expired,
        int ByOwner,
        int ByAdministrator,
        long Captures,
        long Views)
    {
        public static readonly CollectionTotals None = new(0, 0, 0, 0, 0, 0, 0, 0);

        public int Deleted => this.All - this.Active;
    }

    // How many collections were first shared on a UTC day.
    public sealed record CollectionsOnDay(DateOnly Day, int Count);

    // `UploadedUtc` moves to every send of the picture again (the sweep's day counts from the last); `FirstUploadedUtc` is the
    // first, what the day's limits count by (null for "the same as UploadedUtc", as a new upload is).
    public sealed record CollectionUploadRecord(
        string OwnerKeyHash,
        string Sha256,
        int ByteCount,
        int Width,
        int Height,
        DateTimeOffset UploadedUtc,
        string? Connection = null,
        DateTimeOffset? FirstUploadedUtc = null)
    {
        public DateTimeOffset FirstUploaded => this.FirstUploadedUtc ?? this.UploadedUtc;
    }
}
