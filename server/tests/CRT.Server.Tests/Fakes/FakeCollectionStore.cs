using CRT.Server.Handlers.Collections;

namespace CRT.Server.Tests.Fakes
{
    // ###########################################################################################
    // ICollectionStore in memory - the rules MySqlCollectionStore keeps in SQL, kept here in plain code: an id taken is no
    // add, a deleted collection takes no change, and an upload no collection of its key shows is deleted a day after it came.
    // ###########################################################################################
    public sealed class FakeCollectionStore : ICollectionStore
    {
        public Dictionary<string, CollectionRecord> Collections { get; } = new(StringComparer.Ordinal);

        public List<CollectionUploadRecord> Uploads { get; } = [];

        public Task<CollectionRecord?> FindAsync(string id, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Collections.TryGetValue(id, out CollectionRecord? collection) ? collection : null);

        public Task<CollectionRecord?> FindWithImageAsync(string id, string sha256, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? collection))
                return Task.FromResult<CollectionRecord?>(null);

            // As the database's: a capture, its pinout drawing (migration 0029) or its recording (0036).
            List<CollectionImageRecord> images = collection.Images.Where(image => image.Entry.Shows(sha256)).ToList();

            return Task.FromResult<CollectionRecord?>(collection with { Images = images, ImageCount = images.Count });
        }

        public Task<IReadOnlyList<CollectionRecord>> ListAllLiveAsync(DateTimeOffset nowUtc, int skip, int count, CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<CollectionRecord>>(this.Collections.Values
                .Where(collection => !collection.IsDeleted && collection.DeleteAtUtc > nowUtc)
                .OrderByDescending(collection => collection.CreatedUtc)
                .ThenBy(collection => collection.Id, StringComparer.Ordinal)
                .Skip(skip)
                .Take(count)
                .Select(collection => collection with { Images = [], ImageCount = collection.Images.Count })
                .ToList());

        // As the database's: one deleted counts nothing (migration 0034).
        public Task CountViewAsync(string id, CancellationToken cancellationToken = default)
        {
            if (this.CountViewFails)
                throw new InvalidOperationException("The database could not be asked.");

            if (this.Collections.TryGetValue(id, out CollectionRecord? collection) && !collection.IsDeleted)
                this.Collections[id] = collection with { ViewCount = collection.ViewCount + 1 };

            return Task.CompletedTask;
        }

        // The count of a view fails - a database that took the page's read but not the count.
        public bool CountViewFails { get; set; }

        // As the database's: one whose time is up counts as expired, the sweep or not.
        public Task<CollectionTotals> CountTotalsAsync(DateTimeOffset nowUtc, CancellationToken cancellationToken = default)
        {
            List<CollectionRecord> all = this.Collections.Values.ToList();
            List<CollectionRecord> active = all.Where(collection => !collection.IsDeleted && collection.DeleteAtUtc > nowUtc).ToList();

            return Task.FromResult(new CollectionTotals(
                all.Count,
                active.Count,
                active.Count(collection => collection.IsSharingStopped),
                all.Count(collection => collection.DeletedReason == CollectionDeletedReasons.Expired || (!collection.IsDeleted && collection.DeleteAtUtc <= nowUtc)),
                all.Count(collection => collection.DeletedReason == CollectionDeletedReasons.Owner),
                all.Count(collection => collection.DeletedReason == CollectionDeletedReasons.Administrator),
                active.Sum(collection => (long)collection.Images.Count),
                all.Sum(collection => collection.ViewCount)));
        }

        public Task<IReadOnlyList<CollectionsOnDay>> CountCreatedPerDayAsync(DateOnly fromDay, CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<CollectionsOnDay>>(this.Collections.Values
                .Select(collection => DateOnly.FromDateTime(collection.CreatedUtc.UtcDateTime))
                .Where(day => day >= fromDay)
                .GroupBy(day => day)
                .OrderBy(group => group.Key)
                .Select(group => new CollectionsOnDay(group.Key, group.Count()))
                .ToList());

        // Run as a share counts the day's collections - another request coming at that very moment.
        public Action? WhileCountingCreated { get; set; }

        public Task<int> CountCreatedSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default)
        {
            Action? meanwhile = this.WhileCountingCreated;

            this.WhileCountingCreated = null;
            meanwhile?.Invoke();

            return Task.FromResult(this.Collections.Values.Count(collection => collection.Connection == connection && collection.CreatedUtc > sinceUtc));
        }

        public Task<int> CountAllCreatedSinceAsync(DateTimeOffset sinceUtc, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Collections.Values.Count(collection => collection.CreatedUtc > sinceUtc));

        public Task ForgetConnectionsAsync(DateTimeOffset beforeUtc, CancellationToken cancellationToken = default)
        {
            foreach (CollectionRecord collection in this.Collections.Values.Where(collection => collection.Connection is not null && collection.CreatedUtc <= beforeUtc).ToList())
                this.Collections[collection.Id] = collection with { Connection = null };

            for (int at = 0; at < this.Uploads.Count; at++)
            {
                if (this.Uploads[at].Connection is not null && this.Uploads[at].FirstUploaded <= beforeUtc)
                    this.Uploads[at] = this.Uploads[at] with { Connection = null };
            }

            return Task.CompletedTask;
        }

        public Task<bool> AddAsync(CollectionRecord collection, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Collections.TryAdd(collection.Id, collection));

        public Task<CollectionRecord?> FindLiveByOwnerAsync(string ownerKeyHash, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Collections.Values
                .Where(collection => collection.OwnerKeyHash == ownerKeyHash && !collection.IsDeleted)
                .OrderByDescending(collection => collection.CreatedUtc)
                .FirstOrDefault());

        public Task<bool> ReplaceContentAsync(CollectionRecord collection, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(collection.Id, out CollectionRecord? existing) || existing.IsDeleted)
                return Task.FromResult(false);

            // As the database's UPDATE: its owner, where and when it was first shared and its views stay, and a share brings one
            // whose sharing was stopped back (migration 0028).
            this.Collections[collection.Id] = collection with
            {
                OwnerKeyHash = existing.OwnerKeyHash,
                Connection = existing.Connection,
                CreatedUtc = existing.CreatedUtc,
                UnsharedUtc = null,
                ViewCount = existing.ViewCount
            };

            return Task.FromResult(true);
        }

        // As the database's: stopped again keeps the first stop's time.
        public Task<bool> SetUnsharedAsync(string id, DateTimeOffset? unsharedUtc, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? existing) || existing.IsDeleted)
                return Task.FromResult(false);

            this.Collections[id] = existing with { UnsharedUtc = unsharedUtc is null ? null : existing.UnsharedUtc ?? unsharedUtc };

            return Task.FromResult(true);
        }

        public Task<bool> RemoveImageAsync(string id, string sha256, DateTimeOffset whenUtc, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? existing) || existing.IsDeleted)
                return Task.FromResult(false);

            this.Collections[id] = existing with
            {
                UpdatedUtc = whenUtc,
                Images = existing.Images.Where(image => !string.Equals(image.Entry.Sha256, sha256, StringComparison.Ordinal)).ToList()
            };

            return Task.FromResult(true);
        }

        public Task<bool> MarkDeletedAsync(string id, string reason, DateTimeOffset whenUtc, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? existing) || existing.IsDeleted)
                return Task.FromResult(false);

            this.Collections[id] = existing with
            {
                DeletedUtc = whenUtc,
                DeletedReason = reason,
                Title = null,
                Description = null,
                ForumLinks = [],
                Components = null,
                Oscilloscopes = null,
                Images = [],
                ImageCount = 0
            };

            // Its view links go with it (migration 0037).
            this.ViewLinks.RemoveAll(link => string.Equals(link.CollectionId, id, StringComparison.Ordinal));

            return Task.FromResult(true);
        }

        // ###########################################################################################
        // The links to deep captures' views (migration 0037's collection_view_links), as MySqlCollectionStore keeps them.
        // ###########################################################################################
        public List<(string Code, string CollectionId, string Recording, string View, string ViewHash, DateTimeOffset CreatedUtc)> ViewLinks { get; } = [];

        public Task<CollectionViewLinkSave> SaveViewLinkAsync(
            string id, string recordingSha256, string view, string viewHash, string newCode, DateTimeOffset whenUtc, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? existing) || existing.IsDeleted)
                return Task.FromResult(new CollectionViewLinkSave(null, Gone: true));

            foreach (var link in this.ViewLinks)
            {
                if (link.CollectionId == id && link.Recording == recordingSha256 && link.ViewHash == viewHash)
                    return Task.FromResult(new CollectionViewLinkSave(link.Code, Existing: true));
            }

            if (this.ViewLinks.Count(link => link.CollectionId == id) >= CollectionViewLinks.MaximumPerCollection)
                return Task.FromResult(new CollectionViewLinkSave(null, Full: true));

            if (this.ViewLinks.Any(link => link.Code == newCode))
                return Task.FromResult(new CollectionViewLinkSave(null));

            this.ViewLinks.Add((newCode, id, recordingSha256, view, viewHash, whenUtc));
            return Task.FromResult(new CollectionViewLinkSave(newCode));
        }

        public Task<string?> FindViewLinkCodeAsync(string id, string recordingSha256, string viewHash, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.ViewLinks
                .Where(link => link.CollectionId == id && link.Recording == recordingSha256 && link.ViewHash == viewHash)
                .Select(link => (string?)link.Code)
                .FirstOrDefault());

        public Task<CollectionViewLinkTarget?> FindViewLinkAsync(string id, string code, CancellationToken cancellationToken = default)
        {
            foreach (var link in this.ViewLinks)
            {
                if (link.Code == code && link.CollectionId == id)
                    return Task.FromResult<CollectionViewLinkTarget?>(new CollectionViewLinkTarget(link.Recording, link.View));
            }

            return Task.FromResult<CollectionViewLinkTarget?>(null);
        }

        // The captures collections deleted for good showed, by checksum (migration 0035's collection_blocked_captures).
        public HashSet<string> BlockedCaptures { get; } = new(StringComparer.Ordinal);

        // As the database's: deleted as the administrator deletes it, its key marked and its captures - never their pinout
        // drawings - listed, as one step.
        public async Task<bool> MarkDeletedForGoodAsync(string id, DateTimeOffset whenUtc, CancellationToken cancellationToken = default)
        {
            if (!this.Collections.TryGetValue(id, out CollectionRecord? existing) || existing.IsDeleted)
                return false;

            foreach (CollectionImageRecord image in existing.Images)
            {
                this.BlockedCaptures.Add(image.Entry.Sha256);

                if (image.Entry.RecordingSha256 is { } recording)
                    this.BlockedCaptures.Add(recording);
            }

            await this.MarkDeletedAsync(id, CollectionDeletedReasons.Administrator, whenUtc, cancellationToken);
            this.Collections[id] = this.Collections[id] with { ResharingBlockedUtc = whenUtc };

            return true;
        }

        public Task<IReadOnlyCollection<string>> FindBlockedCapturesAsync(IReadOnlyCollection<string> sha256s, CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyCollection<string>>(sha256s.Where(this.BlockedCaptures.Contains).ToHashSet(StringComparer.Ordinal));

        public Task<bool> IsOwnerBlockedAsync(string ownerKeyHash, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Collections.Values.Any(collection => collection.OwnerKeyHash == ownerKeyHash && collection.IsResharingBlocked));

        public Task<IReadOnlyList<string>> ListExpiredAsync(DateTimeOffset nowUtc, CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<string>>(this.Collections.Values
                .Where(collection => !collection.IsDeleted && collection.DeleteAtUtc <= nowUtc)
                .Select(collection => collection.Id)
                .ToList());

        public Task<IReadOnlyDictionary<string, CollectionUploadRecord>> FindUploadsAsync(
            string ownerKeyHash,
            IReadOnlyCollection<string> sha256s,
            CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyDictionary<string, CollectionUploadRecord>>(this.Uploads
                .Where(upload => upload.OwnerKeyHash == ownerKeyHash && sha256s.Contains(upload.Sha256))
                .ToDictionary(upload => upload.Sha256, StringComparer.Ordinal));

        public Task AddUploadAsync(CollectionUploadRecord upload, CancellationToken cancellationToken = default)
        {
            int earlier = this.Uploads.FindIndex(row => row.OwnerKeyHash == upload.OwnerKeyHash && row.Sha256 == upload.Sha256);

            if (earlier < 0)
                this.Uploads.Add(upload);
            else if (upload.UploadedUtc > this.Uploads[earlier].UploadedUtc)
            {
                // As the database's: the last send's time moves, the first stays (migration 0032's first_uploaded_utc).
                this.Uploads[earlier] = this.Uploads[earlier] with
                {
                    UploadedUtc = upload.UploadedUtc,
                    FirstUploadedUtc = this.Uploads[earlier].FirstUploaded
                };
            }

            return Task.CompletedTask;
        }

        public Task<int> CountUploadsSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Uploads.Count(upload => upload.Connection == connection && upload.FirstUploaded > sinceUtc));

        public Task<long> UploadedBytesSinceAsync(string connection, DateTimeOffset sinceUtc, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Uploads.Where(upload => upload.Connection == connection && upload.FirstUploaded > sinceUtc).Sum(upload => (long)upload.ByteCount));

        public Task<long> NewlyStoredBytesSinceAsync(DateTimeOffset sinceUtc, CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Uploads
                .GroupBy(upload => upload.Sha256)
                .Where(picture => picture.Min(upload => upload.FirstUploaded) > sinceUtc)
                .Sum(picture => (long)picture.Max(upload => upload.ByteCount)));

        public Task<long> StoredBytesAsync(CancellationToken cancellationToken = default) =>
            Task.FromResult(this.Uploads.GroupBy(upload => upload.Sha256).Sum(group => (long)group.Max(upload => upload.ByteCount)));

        public Task<IReadOnlyList<string>> DeleteUnusedUploadsAsync(DateTimeOffset uploadedBeforeUtc, CancellationToken cancellationToken = default)
        {
            List<CollectionUploadRecord> unused = this.Uploads
                .Where(upload => upload.UploadedUtc < uploadedBeforeUtc && !this.Collections.Values.Any(collection =>
                    collection.OwnerKeyHash == upload.OwnerKeyHash &&
                    !collection.IsDeleted &&
                    collection.Images.Any(image => image.Entry.Shows(upload.Sha256))))
                .ToList();

            foreach (CollectionUploadRecord upload in unused)
                this.Uploads.Remove(upload);

            IReadOnlyList<string> gone = unused
                .Select(upload => upload.Sha256)
                .Distinct(StringComparer.Ordinal)
                .Where(sha => !this.Uploads.Any(upload => upload.Sha256 == sha))
                .ToList();

            this.AfterDeleteUnusedUploads?.Invoke();

            return Task.FromResult(gone);
        }

        // Run once the unused uploads are gone, before the sweep deletes their bytes - a test sends the same picture again there,
        // as another key may at that very moment.
        public Action? AfterDeleteUnusedUploads { get; set; }

        public Task<bool> IsUploadedAsync(string sha256, CancellationToken cancellationToken = default) =>
            this.IsUploadedFails.Contains(sha256)
                ? throw new InvalidOperationException("The database could not be asked.")
                : Task.FromResult(this.Uploads.Any(upload => upload.Sha256 == sha256));

        // The pictures the database fails to be asked about - a connection dropped mid-sweep.
        public HashSet<string> IsUploadedFails { get; } = [];
    }
}
