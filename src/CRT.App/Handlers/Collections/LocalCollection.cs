using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using Handlers.DataHandling;

namespace Handlers.Collections
{
    // ###########################################################################################
    // AN OSCILLOSCOPE COLLECTION ON THIS COMPUTER (2026-11-26; CRT.Data's CollectionRules says what one is) - made from the
    // component info window's captures, kept here until it is shared, and after: the page on the server is made from it, so
    // a change here is shared again with "Share" (CollectionSharing). One board's, as every collection is.
    //
    // Kept by CollectionStore as "collection.json" in a folder of its own, beside its captures. A field a later CRT writes is
    // kept and written back (JsonExtensionData), as a device's and a workbook's are.
    // ###########################################################################################
    public sealed record LocalCollection
    {
        [JsonPropertyName("localId")] public string LocalId { get; init; } = string.Empty;

        [JsonPropertyName("hardwareName")] public string HardwareName { get; init; } = string.Empty;

        [JsonPropertyName("boardName")] public string BoardName { get; init; } = string.Empty;

        [JsonPropertyName("region")] public string? Region { get; init; }

        [JsonPropertyName("title")] public string? Title { get; init; }

        [JsonPropertyName("description")] public string? Description { get; init; }

        [JsonPropertyName("forumLinks")] public IReadOnlyList<string> ForumLinks { get; init; } = [];

        // Whether "Share" lists ForumLinks on the page (owner request, 2026-11-30: "for the "Internet posts" it should be optional,
        // if the user wants this listed or not when sharing. Have some checkbox for it") - kept here either way. Listed until it is
        // unchecked, as every collection kept before was (a file without the field reads as true).
        [JsonPropertyName("listPostsOnPage")] public bool ListPostsOnPage { get; init; } = true;

        // The "Delete in" chosen (CollectionRules.Lifetimes) - counted from the day it is shared, or kept longer.
        [JsonPropertyName("lifetime")] public string Lifetime { get; init; } = CollectionRules.DefaultLifetimeKey;

        // When the server deletes it - set as it is shared, moved by "Keep it longer".
        [JsonPropertyName("deleteAtUtc")] public DateTimeOffset? DeleteAtUtc { get; init; }

        [JsonPropertyName("createdUtc")] public DateTimeOffset CreatedUtc { get; init; }

        // Once shared: the server's id for it, its page, when, and what was sent (CollectionSharing.ContentHash) - so a change
        // since is known.
        [JsonPropertyName("serverId")] public string? ServerId { get; init; }

        [JsonPropertyName("pageUrl")] public string? PageUrl { get; init; }

        [JsonPropertyName("sharedUtc")] public DateTimeOffset? SharedUtc { get; init; }

        [JsonPropertyName("sharedContentHash")] public string? SharedContentHash { get; init; }

        // ###########################################################################################
        // *** THE KEY ITS PAGE IS OWNED BY (owner decision, 2026-11-28: "Entirely remove the new "Account" possibility"; asked,
        // "Anybody, no account"; CollectionRules.IsOwnerKey). *** Made as it is first shared and kept here ALONE - so only this
        // computer changes, stops or deletes its page; CRT on another computer cannot (owner request, the same day: "It must also
        // be clear that the collection is then tied to the computer"). Null until it is shared. A collection shared with an
        // account before then has none, and counts as not shared: "Share" makes a new page. (The account it was shared with, and
        // the comments read, were kept here until then - left in the file, JsonExtensionData, and read no more.)
        // ###########################################################################################
        [JsonPropertyName("ownerKey")] public string? OwnerKey { get; init; }

        // When its owner pressed "Stop sharing" (owner decision, 2026-11-27: "Offline, same link back") - its page offline, kept
        // on the server under its link, until "Share" brings it back. Null while it is shared, or never was.
        [JsonPropertyName("sharingStoppedUtc")] public DateTimeOffset? SharingStoppedUtc { get; init; }

        [JsonPropertyName("captures")] public IReadOnlyList<LocalCapture> Captures { get; init; } = [];

        [JsonExtensionData] public Dictionary<string, JsonElement>? Unknown { get; init; }

        // It has a page on the server that this computer owns - shown, or offline with its sharing stopped.
        [JsonIgnore] public bool IsShared => this.ServerId is not null && CollectionRules.IsOwnerKey(this.OwnerKey);

        // Every capture's picture is the one its page shows - just shared - or it has no page any more.
        public LocalCollection WithPicturesOnPage() => this with
        {
            Captures = [.. this.Captures.Select(capture => capture.PictureOnPage is null ? capture : capture with { PictureOnPage = null })]
        };

        // Its page is up for anybody with the link.
        [JsonIgnore] public bool IsOnline => this.IsShared && this.SharingStoppedUtc is null;

        // ###########################################################################################
        // *** SHARED WITH AN ACCOUNT BEFORE 2026-11-28, ITS PAGE STILL ON THE SERVER (code review, 2026-11-28). *** No key of this
        // computer owns it, so it reads as not shared (IsShared) - yet it stays on the server until its date (online, or offline
        // if its sharing was stopped), and CRT can neither change nor delete it (the administrator's delete on the website can).
        // So the window, the list and "Delete collection" say so, never "on this computer only". "Share" makes a page of its own
        // under a key (CollectionWindow.WithOwnerKey), the old page's link and date moved to `EarlierPageUrl` and
        // `EarlierPageDeleteAtUtc` - kept, so a share that then fails still knows of it (second code review, the same day: they
        // were cleared before anything was sent).
        // ###########################################################################################
        [JsonPropertyName("earlierPageUrl")] public string? EarlierPageUrl { get; init; }

        [JsonPropertyName("earlierPageDeleteAtUtc")] public DateTimeOffset? EarlierPageDeleteAtUtc { get; init; }

        // That old page - when it goes and its link - while it is still on the server at `now`, whether or not this computer has
        // shared a page of its own since (third code review, 2026-11-28: once it had, the old page was never said again); else
        // null.
        public (DateTimeOffset Goes, string? Url)? PageNoKeyOwns(DateTimeOffset now)
        {
            bool notMovedYet = this.ServerId is not null && !CollectionRules.IsOwnerKey(this.OwnerKey);
            DateTimeOffset? goes = notMovedYet ? this.DeleteAtUtc : this.EarlierPageDeleteAtUtc;

            return goes is { } at && at > now ? (at, notMovedYet ? this.PageUrl : this.EarlierPageUrl) : null;
        }
    }

    // ###########################################################################################
    // One capture: its PNG by checksum (beside the collection's file), the pin it is of - the baseline's shown as it was taken,
    // changed in the collection window since 2026-11-29 (CollectionCaptures.WithPin) - the oscilloscope's settings read back
    // as it was taken, and what the component info window showed of its component then - the facts and pins (`Component`) and
    // the drawn pinout with this pin marked, a PNG by checksum beside the captures (`PinoutSha256`; CollectionStore.AddCapture).
    // A baseline an earlier CRT kept here is left in the file (JsonExtensionData) and never sent - owner decision,
    // 2026-11-27: the baseline "is not relevant".
    // ###########################################################################################
    public sealed record LocalCapture
    {
        [JsonPropertyName("sha256")] public string Sha256 { get; init; } = string.Empty;

        [JsonPropertyName("componentLabel")] public string ComponentLabel { get; init; } = string.Empty;

        [JsonPropertyName("pin")] public string? Pin { get; init; }

        [JsonPropertyName("signalName")] public string? SignalName { get; init; }

        [JsonPropertyName("expectedReading")] public string? ExpectedReading { get; init; }

        [JsonPropertyName("timePerDivision")] public string? TimePerDivision { get; init; }

        [JsonPropertyName("voltsPerDivision")] public string? VoltsPerDivision { get; init; }

        [JsonPropertyName("triggerLevel")] public string? TriggerLevel { get; init; }

        [JsonPropertyName("component")] public CollectionComponent? Component { get; init; }

        [JsonPropertyName("pinoutSha256")] public string? PinoutSha256 { get; init; }

        // The oscilloscope it was taken with - its vendor and model as the "Oscilloscope" tab had them picked ("Rigol | DS1054Z";
        // owner requests, 2026-11-28 and 2026-11-29: shown under the board on the page). Null for one taken before CRT kept it.
        [JsonPropertyName("oscilloscope")] public string? Oscilloscope { get; init; }

        [JsonPropertyName("caption")] public string? Caption { get; init; }

        // Its own headline, one line typed in the collection window (owner request, 2026-11-29: "For each image, then do have an
        // editable headline") - over it on its page. Null for none: the page heads it by its component.
        [JsonPropertyName("headline")] public string? Headline { get; init; }

        [JsonPropertyName("capturedUtc")] public DateTimeOffset CapturedUtc { get; init; }

        // ###########################################################################################
        // A DEEP CAPTURE (owner request, 2026-12-03: "give the user a possibility to do an image capture or a "deep capture""): its
        // recording by checksum, beside the captures ("<sha256>.crtrec"), and the view its picture is drawn by (RecordingView; null as
        // captured) - the PNG stays what the capture is known by. Null for a picture of the oscilloscope's screen.
        // ###########################################################################################
        [JsonPropertyName("recordingSha256")] public string? RecordingSha256 { get; init; }

        [JsonPropertyName("recordingView")] public string? RecordingView { get; init; }

        // The picture its shared page still shows, once "Set view as thumbnail" made another of it - until the next share. "Delete image"
        // takes that one off the page.
        [JsonPropertyName("pictureOnPage")] public string? PictureOnPage { get; init; }

        [JsonExtensionData] public Dictionary<string, JsonElement>? Unknown { get; init; }

        [JsonIgnore] public bool IsDeep => DataTreeLayout.IsSha256(this.RecordingSha256);
    }
}
