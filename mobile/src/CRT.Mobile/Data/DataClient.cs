using System.Collections.Concurrent;
using System.Net;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization.Metadata;

namespace CRT.Mobile.Data;

// Where what was read came from: the server, or the copy saved on the phone - and then why, as
// the page says it (PageViewModel.NoticeFor).
public enum ReadFrom
{
    Server,

    // No network, or no answer in time.
    SavedCopyNoConnection,

    // The server answered, but with an error or with something that is not the data.
    SavedCopyServerFailing,

    // On mobile data, with Settings' "Download over Wi-Fi only": not asked for a newer one.
    SavedCopyUpdatesWaitForWifi,
}

public sealed record Loaded<T>(T Value, ReadFrom From);

// ###########################################################################################
// READS THE DESKTOP CRT'S PUBLISHED DATA, KEEPING A COPY ON THE PHONE.
//
// The main file and a board file are asked for again each time they are opened, sending the
// ETag of the copy kept here, so the server answers "304 Not Modified" when nothing changed and
// nothing is downloaded twice (TagsToSend, for the server's Apache). When the server cannot be reached, or answers with an error or
// with something that is not the data, the kept copy is used, and the answer says so and why
// (Loaded.From).
//
// A stored file never changes - it is named by its checksum - so once it is here it is never
// fetched again, and a download is kept only when its bytes match that checksum.
//
// Nothing is written over a kept copy until the new bytes have been read and checked, so a
// broken download never replaces data that worked.
//
// What no saved board names any more is deleted (CacheCleanup), everything with Settings'
// "Delete downloaded data" (DeleteAllAsync), and with Settings' "Download updates over Wi-Fi
// only" on mobile data a saved copy is shown without asking (UpdatesWait).
// ###########################################################################################
public sealed class DataClient(HttpClient http, Uri root, string cacheFolder)
{
    // The cache's own names - the main file's copy, a board file's copy, the ETag beside a copy -
    // which CacheCleanup maps by.
    internal const string MainCopyName = "main.json";

    internal const string EtagSuffix = ".etag";

    internal static string BoardCopyName(string boardId) => $"boards/{DataClient.FolderNameFor(boardId)}/board.json";

    // True while a saved main or board file is to be shown as it is, without asking the server
    // for a newer one: on mobile data with Settings' "Download over Wi-Fi only" (owner
    // request, 2026-12-13; App sets it). What is not on the phone yet is downloaded all the same -
    // it was asked for, and there is nothing else to show - and so is every stored file: those
    // never change, so only a board file can bring a newer one.
    public Func<bool> UpdatesWait { get; init; } = () => false;

    // How long after it is asked for the cleanup runs - the desktop's waits for the launch's own
    // work too. Shorter in the tests.
    internal TimeSpan CleanupAfter { get; init; } = TimeSpan.FromSeconds(20);

    private readonly Lock cleanupLock = new();
    private readonly SemaphoreSlim cleanupGate = new(1, 1);

    // The run asked for and not started yet: asked again before it starts, it is the same run.
    private Task? cleanupWaiting;

    // The downloads running now, by the path they are stored under: a thumbnail being fetched
    // while the same schematic is opened is one download, not two. By path, not checksum
    // (2026-12-11): the same bytes named once .png and once .pdf are two stored files, and the
    // second asked for was handed the first one's path.
    private readonly ConcurrentDictionary<string, Lazy<Task<string>>> downloads = new();

    // The board files being read now, by board: the board list reading a board's date while that
    // board is opened is one download, not two (2026-12-11). Each caller stops waiting when its
    // own token says so; the read itself runs on, and its copy is kept for the next.
    private readonly ConcurrentDictionary<string, Lazy<Task<Loaded<BoardFile>>>> boardReads = new();

    // How long a download may go without a byte before it is given up. HttpClient's own time-out
    // ends with the headers, and a stalled download would hold every page waiting for its file
    // until the app is ended. Shorter in the tests.
    internal TimeSpan StallAfter { get; init; } = TimeSpan.FromSeconds(30);

    public Task<Loaded<MainFile>> GetMainFileAsync(CancellationToken cancel = default) =>
        this.GetDocumentAsync(
            DataTree.MainFilePath,
            Path.Combine(cacheFolder, DataClient.MainCopyName),
            DataJson.Default.MainFile,
            file => file.FormatVersion,
            "The list of boards",
            cancel);

    // ###########################################################################################
    // The date in the board's file as saved on this phone (its revisionDate, as written), or null
    // when there is no copy or it cannot be read - without asking the server, so the board list
    // shows it with the boards' names (owner request, 2026-12-12: "can't it be shown in the same
    // time as the other text?"). Only its start is read (code review, 2026-12-12): a board's file
    // can be over 1 MB, and the desktop writes the date in its first few hundred bytes - the whole
    // file only when the date is not there. Read off the UI thread.
    // ###########################################################################################
    public string? SavedRevisionDate(string boardId)
    {
        const int start = 8192;

        try
        {
            string path = this.BoardCopyPath(boardId);

            if (!File.Exists(path))
                return null;

            using FileStream file = File.OpenRead(path);
            byte[] head = new byte[(int)Math.Min(file.Length, start)];
            file.ReadExactly(head);

            if (DataClient.TryReadRevisionDate(head, whole: head.Length == file.Length, out string? date))
                return date;

            file.Position = 0;
            byte[] all = new byte[file.Length];
            file.ReadExactly(all);

            return DataClient.TryReadRevisionDate(all, whole: true, out date) ? date : null;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException)
        {
            return null;
        }
    }

    // The board file's own revisionDate in `json` - true once that is known (null for none), false
    // when `json` is only the file's start and ends before it is.
    private static bool TryReadRevisionDate(ReadOnlySpan<byte> json, bool whole, out string? date)
    {
        date = null;
        var reader = new Utf8JsonReader(json, isFinalBlock: whole, state: default);

        if (!reader.Read())
            return whole;

        if (reader.TokenType != JsonTokenType.StartObject)
            return true;

        while (true)
        {
            if (!reader.Read())
                return whole;

            if (reader.TokenType != JsonTokenType.PropertyName)
                return true;

            bool isDate = reader.ValueTextEquals("revisionDate");

            if (!reader.Read())
                return whole;

            if (isDate)
            {
                date = reader.TokenType == JsonTokenType.String ? reader.GetString() : null;
                return true;
            }

            if (!reader.TrySkip())
                return whole;
        }
    }

    private string BoardCopyPath(string boardId) => Path.Combine([cacheFolder, .. DataClient.BoardCopyName(boardId).Split('/')]);

    // ###########################################################################################
    // THE CLEANUP (CacheCleanup), off the UI thread and one at a time, a while after it is asked
    // for: at the start (App), and when a main or board file came in changed - which may leave
    // files no board names any more. Asked again before it starts, it runs once. The task ends with
    // the run.
    // ###########################################################################################
    public Task CleanUpSoon()
    {
        lock (this.cleanupLock)
            return this.cleanupWaiting ??= this.CleanUpAfterAsync();
    }

    private async Task CleanUpAfterAsync()
    {
        // Back to the caller first, so the run is in cleanupWaiting before it can let go of it.
        await Task.Yield();
        await Task.Delay(this.CleanupAfter).ConfigureAwait(false);
        await this.cleanupGate.WaitAsync().ConfigureAwait(false);

        try
        {
            // Asked for from now on, it is a run of its own - after this one.
            lock (this.cleanupLock)
                this.cleanupWaiting = null;

            await Task.Run(() => CacheCleanup.Run(cacheFolder)).ConfigureAwait(false);
        }
        finally
        {
            this.cleanupGate.Release();
        }
    }

    // ###########################################################################################
    // How much the phone holds of the data, in bytes - what Settings shows. Off the UI thread; a
    // file gone while counted is not counted.
    // ###########################################################################################
    public long SavedBytes()
    {
        long total = 0;

        try
        {
            if (!Directory.Exists(cacheFolder))
                return 0;

            foreach (string path in Directory.EnumerateFiles(cacheFolder, "*", SearchOption.AllDirectories))
            {
                try
                {
                    total += new FileInfo(path).Length;
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    // Gone, or not to be read: not counted.
                }
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // A folder that would not be walked: what was counted so far.
        }

        return total;
    }

    // ###########################################################################################
    // EVERYTHING DOWNLOADED DELETED - Settings' "Delete downloaded data" (owner request,
    // 2026-12-14: "a possibility to clear all downloaded data"): every file in the cache, the main
    // file, the board files, their ETags and the stored files, and the folders left empty. What is
    // opened next is downloaded again. Not while the cleanup runs, and off the UI thread. A
    // download still coming may lose its part, and then fails - its page, if one still waits, says
    // so with "Try again". A main or board file asked for meanwhile is asked for whole when its
    // copy is gone (GetDocumentAsync). A file that will not go stays, and is counted.
    // What the phone remembers (settings.json) and the board views not yet sent are not in the
    // cache, and stay.
    // ###########################################################################################
    public async Task DeleteAllAsync()
    {
        await this.cleanupGate.WaitAsync().ConfigureAwait(false);

        try
        {
            await Task.Run(() => DataClient.DeleteEverythingIn(cacheFolder)).ConfigureAwait(false);
        }
        finally
        {
            this.cleanupGate.Release();
        }
    }

    private static void DeleteEverythingIn(string folder)
    {
        try
        {
            if (!Directory.Exists(folder))
                return;

            foreach (string path in Directory.GetFiles(folder, "*", SearchOption.AllDirectories))
                DataClient.DeleteQuietly(path);

            // The deepest first, so each is empty when its turn comes.
            foreach (string path in Directory.GetDirectories(folder, "*", SearchOption.AllDirectories).OrderByDescending(p => p.Length))
            {
                try
                {
                    Directory.Delete(path);
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    // Not empty - a file that would not go, or one a download has just written.
                }
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // A folder that would not be walked: what went, went.
        }
    }

    public Task<Loaded<BoardFile>> GetBoardAsync(string boardId, CancellationToken cancel = default)
    {
        // A page already closed starts no download (code review, 2026-12-12): the board list asks for
        // its next board's file as the last one's date comes, which may be after it was closed.
        if (cancel.IsCancellationRequested)
            return Task.FromCanceled<Loaded<BoardFile>>(cancel);

        Lazy<Task<Loaded<BoardFile>>> read = this.boardReads.GetOrAdd(
            boardId,
            _ => new Lazy<Task<Loaded<BoardFile>>>(() => this.ReadBoardAsync(boardId)));

        return read.Value.WaitAsync(cancel);
    }

    private async Task<Loaded<BoardFile>> ReadBoardAsync(string boardId)
    {
        try
        {
            Loaded<BoardFile> loaded = await this.GetDocumentAsync(
                DataTree.BoardFilePath(boardId),
                this.BoardCopyPath(boardId),
                DataJson.Default.BoardFile,
                file => file.FormatVersion,
                $"The board {boardId}",
                CancellationToken.None).ConfigureAwait(false);

            loaded.Value.BoardId = boardId;
            return loaded;
        }
        finally
        {
            this.boardReads.TryRemove(boardId, out _);
        }
    }

    // Where one of the board's files ("Board Layout 250407 NTSC.png") is on the phone,
    // downloaded first when it is not here yet.
    public Task<string> GetFileAsync(BoardFile board, string name, CancellationToken cancel = default)
    {
        StoredFileRow file = board.Files.FirstOrDefault(f => f.Name == name)
            ?? throw new InvalidDataException($"The board lists no file named [{name}].");

        // StoredFilePath refuses anything but a checksum, so the path stays inside the cache.
        string treePath = DataTree.StoredFilePath(file.Sha256, file.Name);
        string localPath = Path.Combine([cacheFolder, .. treePath.Split('/')]);

        if (File.Exists(localPath))
            return Task.FromResult(localPath);

        Lazy<Task<string>> download = this.downloads.GetOrAdd(
            treePath,
            _ => new Lazy<Task<string>>(() => this.DownloadAsync(treePath, file.Sha256, localPath)));

        // The download itself is not cancelled with the page that asked: it lands in the cache
        // for the next time, and another page may be waiting for it too.
        return download.Value.WaitAsync(cancel);
    }

    private async Task<string> DownloadAsync(string treePath, string sha256, string localPath)
    {
        // One part per stored file - its downloads are one at a time (`downloads`). A download
        // the app never finished, ended by iOS while suspended, leaves its part, which a part
        // named anew each time would leave for good, one more for every try; this one is
        // written over by the next.
        string partPath = localPath + ".part";

        try
        {
            using HttpResponseMessage response = await http
                .GetAsync(DataTree.AddressOf(root, treePath), HttpCompletionOption.ResponseHeadersRead)
                .ConfigureAwait(false);

            response.EnsureSuccessStatusCode();

            // Made as the file starts coming, not before it is asked for: "Delete downloaded data"
            // takes the empty folders too (DeleteAllAsync).
            Directory.CreateDirectory(Path.GetDirectoryName(localPath)!);

            await using (Stream body = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
            await using (FileStream part = File.Create(partPath))
            using (var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256))
            using (var stalled = new CancellationTokenSource(this.StallAfter))
            {
                byte[] buffer = new byte[81920];
                int read;

                while ((read = await NextAsync().ConfigureAwait(false)) > 0)
                {
                    stalled.CancelAfter(this.StallAfter);
                    hash.AppendData(buffer, 0, read);
                    await part.WriteAsync(buffer.AsMemory(0, read)).ConfigureAwait(false);
                }

                // *** A DOWNLOAD CUT OFF HALF WAY SAID "THE RESPONSE ENDED PREMATURELY, WITH AT LEAST 996
                // ADDITIONAL BYTES EXPECTED" (code review, 2026-12-29). *** .NET's own handler, the Android
                // app's, tells of a connection lost in a file's body as an IOException, which a page takes
                // for the phone's own trouble. Reading it alone: a file that cannot be written is that.
                async Task<int> NextAsync()
                {
                    try
                    {
                        return await body.ReadAsync(buffer, stalled.Token).ConfigureAwait(false);
                    }
                    catch (OperationCanceledException e) when (stalled.IsCancellationRequested)
                    {
                        // Said as a connection lost, which it most likely is.
                        throw new HttpRequestException($"The download of [{treePath}] stopped coming.", e);
                    }
                    catch (IOException e)
                    {
                        throw new HttpRequestException($"The connection was lost as [{treePath}] came.", e);
                    }
                }

                if (Convert.ToHexStringLower(hash.GetHashAndReset()) != sha256)
                    throw new InvalidDataException($"The download of [{treePath}] did not match its checksum.");
            }

            File.Move(partPath, localPath, overwrite: true);
            return localPath;
        }
        finally
        {
            // Only a failed download leaves its part behind. A part that cannot be deleted is
            // written over by the next try - which must be let start (code review, 2026-12-12):
            // left in `downloads`, the failed download was handed out until the app was ended.
            DataClient.DeleteQuietly(partPath);
            this.downloads.TryRemove(treePath, out _);
        }
    }

    private async Task<Loaded<T>> GetDocumentAsync<T>(
        string treePath, string localPath, JsonTypeInfo<T> type, Func<T, int> versionOf, string what, CancellationToken cancel)
    {
        string etagPath = localPath + DataClient.EtagSuffix;
        bool haveCopy = File.Exists(localPath);

        // Updates waiting for Wi-Fi (UpdatesWait): the copy as it is. One that will not read is
        // asked for anew - there is nothing else to show.
        if (haveCopy && this.UpdatesWait())
        {
            try
            {
                return new Loaded<T>(await ReadCopyAsync().ConfigureAwait(false), ReadFrom.SavedCopyUpdatesWaitForWifi);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException or InvalidDataException)
            {
                // Downloaded below, as if there were no copy - so without its ETag, or the server's
                // "not modified" would hand back the copy that will not read.
                haveCopy = false;
            }
        }

        using var request = new HttpRequestMessage(HttpMethod.Get, DataTree.AddressOf(root, treePath));

        if (haveCopy && await DataClient.ReadTagAsync(etagPath, cancel).ConfigureAwait(false) is { } etag)
        {
            foreach (EntityTagHeaderValue tag in DataClient.TagsToSend(etag))
                request.Headers.IfNoneMatch.Add(tag);
        }

        HttpResponseMessage response;

        try
        {
            response = await http.SendAsync(request, cancel).ConfigureAwait(false);
        }
        catch (Exception e) when (StillHaveCopy() && DataClient.IsUnreachable(e, cancel))
        {
            return new Loaded<T>(await ReadCopyAsync().ConfigureAwait(false), ReadFrom.SavedCopyNoConnection);
        }

        using (response)
        {
            if (haveCopy && response.StatusCode == HttpStatusCode.NotModified)
            {
                try
                {
                    return new Loaded<T>(await ReadCopyAsync().ConfigureAwait(false), ReadFrom.Server);
                }
                catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
                {
                    // Its copy deleted while it was asked for, or as it was read (code review,
                    // 2026-12-15): asked for whole, below.
                }

                return await this.GetDocumentAsync(treePath, localPath, type, versionOf, what, cancel).ConfigureAwait(false);
            }

            // The server is there but not answering properly (down for maintenance, say).
            if (StillHaveCopy() && !response.IsSuccessStatusCode)
                return new Loaded<T>(await ReadCopyAsync().ConfigureAwait(false), ReadFrom.SavedCopyServerFailing);

            response.EnsureSuccessStatusCode();

            byte[] bytes = await response.Content.ReadAsByteArrayAsync(cancel).ConfigureAwait(false);

            // Read before anything is written: a file that cannot be read never replaces the copy,
            // which is shown instead, as for a server answering with an error - a page served in
            // the data's place (a host's maintenance page or an error's JSON, with 200) is not the
            // data. A newer format is said as such, and never replaced by the copy (Read).
            T value;

            try
            {
                value = Read(bytes);
            }
            catch (Exception e) when (StillHaveCopy() && e is JsonException or InvalidDataException)
            {
                return new Loaded<T>(await ReadCopyAsync().ConfigureAwait(false), ReadFrom.SavedCopyServerFailing);
            }

            Directory.CreateDirectory(Path.GetDirectoryName(localPath)!);
            // A part of its own, as two pages may read the same document at once - deleted when the
            // write fails (a full phone), or each try left one more (code review, 2026-12-12).
            string partPath = $"{localPath}.{Guid.NewGuid():N}.part";

            try
            {
                await File.WriteAllBytesAsync(partPath, bytes, CancellationToken.None).ConfigureAwait(false);
                File.Move(partPath, localPath, overwrite: true);
            }
            catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
            {
                // "Delete downloaded data" took its part, or its folder, as it was written: the
                // file came all the same, and is shown - and downloaded again next time, as
                // everything deleted is - not a "file not found" on the page.
                DataClient.DeleteQuietly(partPath);
                return new Loaded<T>(value, ReadFrom.Server);
            }
            catch
            {
                DataClient.DeleteQuietly(partPath);
                throw;
            }

            // Written after the file, so at worst an older ETag sits beside a newer file - which
            // only costs one download more. So one that cannot be written fails nothing (code
            // review, 2026-12-12): the new file is on the phone, and is what is handed back.
            try
            {
                if (response.Headers.ETag is { } newTag)
                    await File.WriteAllTextAsync(etagPath, newTag.ToString(), CancellationToken.None).ConfigureAwait(false);
                else
                    File.Delete(etagPath);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                // The next read downloads the file once more.
            }

            // A copy replaced by a changed one may have named files this one does not.
            if (haveCopy)
                _ = this.CleanUpSoon();

            return new Loaded<T>(value, ReadFrom.Server);
        }

        async Task<T> ReadCopyAsync() => Read(await File.ReadAllBytesAsync(localPath, cancel).ConfigureAwait(false));

        // The copy may have been deleted while the server was asked ("Delete downloaded data"):
        // then what it would have stood in for is said - no connection, the server's error -
        // not that its file is missing.
        bool StillHaveCopy() => haveCopy && File.Exists(localPath);

        T Read(byte[] json)
        {
            T? read;

            try
            {
                read = JsonSerializer.Deserialize(json, type);
            }
            catch (JsonException) when (DataClient.FormatVersionIn(json) is { } newer && newer > DataTree.FormatVersion)
            {
                // A newer format need not read as this one at all - and is still said as newer,
                // not as broken, or the copy would be shown with nothing saying to update.
                throw new DataTooNewException(what, newer);
            }

            T value = read ?? throw new InvalidDataException($"{what} is empty.");
            int version = versionOf(value);

            // Every file the desktop CRT publishes says its format: one that does not ("{}", an
            // error's JSON) is not the data, and would have shown an empty list.
            if (version < 1)
                throw new InvalidDataException($"{what} has no format version.");

            return version > DataTree.FormatVersion ? throw new DataTooNewException(what, version) : value;
        }
    }

    // The top-level "formatVersion" of a file that did not read as this app's format, or null
    // when it has none or is not JSON.
    private static int? FormatVersionIn(byte[] json)
    {
        try
        {
            var reader = new Utf8JsonReader(json);

            if (!reader.Read() || reader.TokenType != JsonTokenType.StartObject)
                return null;

            while (reader.Read() && reader.TokenType == JsonTokenType.PropertyName)
            {
                bool isVersion = reader.ValueTextEquals("formatVersion"u8);
                reader.Read();

                if (isVersion)
                    return reader.TokenType == JsonTokenType.Number && reader.TryGetInt32(out int version) ? version : null;

                reader.Skip();
            }
        }
        catch (JsonException)
        {
            // Broken before its version came.
        }

        return null;
    }

    // The ETag saved beside a copy - none when there is none, or when "Delete downloaded data" took
    // it as it was read (code review, 2026-12-15): then the file is asked for whole, not failed with
    // "file not found".
    private static async Task<EntityTagHeaderValue?> ReadTagAsync(string etagPath, CancellationToken cancel)
    {
        try
        {
            return EntityTagHeaderValue.TryParse(await File.ReadAllTextAsync(etagPath, cancel).ConfigureAwait(false), out EntityTagHeaderValue? etag)
                ? etag
                : null;
        }
        catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
        {
            return null;
        }
    }

    // ###########################################################################################
    // *** EVERY CHECK DOWNLOADED THE WHOLE FILE AGAIN (found 2026-12-13). *** The server's Apache
    // gives a compressed answer its ETag with "-gzip" added, and never matches that tag when it
    // comes back (mod_deflate's DeflateAlterETag, Apache bug 45023) - the same tag without it
    // gets "304 Not Modified". So both are sent, as HTTP allows a list: a server that matches
    // its own tag does so with the first. The tag without the suffix names the file as it is
    // uncompressed, which is what the copy here is. "-br" is mod_brotli's, which the iPhone's
    // "Accept-Encoding" would get were it turned on.
    // ###########################################################################################
    internal static IEnumerable<EntityTagHeaderValue> TagsToSend(EntityTagHeaderValue saved)
    {
        yield return saved;

        foreach (string suffix in (string[])["-gzip\"", "-br\""])
        {
            if (saved.Tag.Length > suffix.Length + 1 && saved.Tag.EndsWith(suffix, StringComparison.Ordinal))
            {
                yield return new EntityTagHeaderValue(saved.Tag[..^suffix.Length] + "\"", saved.IsWeak);
                yield break;
            }
        }
    }

    // No network, a name that does not resolve, or a time-out - but not the caller cancelling.
    private static bool IsUnreachable(Exception e, CancellationToken cancel) =>
        e is HttpRequestException || (e is TaskCanceledException && !cancel.IsCancellationRequested);

    // A board's folder in the cache is named by a checksum of its id, so no id - "ZX Spectrum/
    // Spectrum 16K-48K/Issue 4B", or one holding "..", say - can reach outside the cache.
    // A leftover part deleted if it can be - one that cannot stays, and fails nothing.
    private static void DeleteQuietly(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Left for the next try to write over, or for the phone to empty with the cache.
        }
    }

    internal static string FolderNameFor(string boardId) =>
        Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(boardId.Trim().Trim('/'))))[..16];
}
