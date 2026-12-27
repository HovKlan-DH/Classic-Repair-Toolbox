using System;
using System.Collections.Generic;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // THE COLLECTION ROUTES' BODIES (2026-11-26; CollectionRules says what a collection is). One record per request and answer,
    // built by CRT and bound by the server - or written by the server and read by CRT - in ReviewApiContract's WireSettings, so
    // a renamed field fails the build or CollectionWireContractTests (CRT.App.Tests), never a person's share.
    //
    // *** NO ACCOUNT (owner decision, 2026-11-28: "Entirely remove the new "Account" possibility ... I do not want the
    // possibility for everyone to create an account"; asked, "Anybody, no account"; server 17.0.0). *** A collection is owned by
    // the KEY its CRT made for it as it first shared it (CollectionRules.IsOwnerKey), kept with the collection on that computer -
    // every request carries it (OwnerKeyHeader), and only that key changes or deletes the page. The server keeps its hash alone.
    //
    // HOW CRT SHARES A COLLECTION:
    //
    //   1. POST /api/collections (or PUT /api/collections/<id> for one shared before) with the WHOLE collection as it is now -
    //      its captures named by checksum. The server answers 201/200, or 409 naming the captures it does not hold yet
    //      (CollectionRefusalAnswer.MissingImages).
    //   2. Each of those PUT /api/collections/images/<sha256>, the PNG's bytes as the body - checked by CollectionPng - or a deep
    //      capture's recording's (server 21.1.0), checked by CollectionRecording.
    //   3. The first request again.
    //
    // So a collection changed later sends only the captures added since, and a capture the server lost (its upload gone after
    // its collection went) is simply sent again. A first share sent again under the same key, its answer lost the first time,
    // changes the page it made - never makes a second.
    // ###########################################################################################
    public static class CollectionRoutes
    {
        public const string Collections = "/api/collections";

        public const string Images = "/api/collections/images";

        // The header every request carries the collection's key in.
        public const string OwnerKeyHeader = "X-CRT-Collection-Key";

        // The public pages, under the site (Apache forwards "/collections/" to the service, as it does "/api/").
        public const string PagePath = "/collections";

        // PUT - the owner stops sharing a collection, or shares it again (CollectionSharingRequest; server 15.1.0).
        public static string SharingOf(string id) => $"{CollectionRoutes.Collections}/{id}/sharing";

        // DELETE - the owner deletes one capture, and the page shows it no more at once, its deletion date left as it is
        // (owner request, 2026-11-28; server 16.1.0). Answered with the collection's CollectionAnswer; 410 once it is deleted.
        public static string ImageOf(string id, string sha256) => $"{CollectionRoutes.Collections}/{id}/images/{sha256}";
    }

    // ###########################################################################################
    // "STOP SHARING" (owner decision, 2026-11-27: "Offline, same link back"): PUT /api/collections/<id>/sharing with Shared
    // false takes the page offline - its link says it is not shared at the moment, its captures are kept, its deletion date
    // keeps counting - and Shared true brings it back under the same link, as "Share" (the whole collection sent again) does.
    // Answered with the collection's CollectionAnswer; 410 once it is deleted.
    // ###########################################################################################
    public sealed record CollectionSharingRequest(bool Shared);

    // ###########################################################################################
    // A collection as CRT shares it - the whole of it, every time.
    //
    //   HardwareName, BoardName  the board, as CRT's drop-down lists name it; Region the one shown when captured, if the board
    //                            has regions.
    //   Title, Description       the owner's words, shown on the page as typed (encoded, never read as markup).
    //   ForumLinks               the threads where it was posted (CollectionRules.IsForumLink).
    //   DeleteAtUtc              when the server deletes it - the "Delete in" chosen, counted from the share (CollectionRules
    //                            .Lifetimes, at most a year ahead), the midnight after the day it names (CollectionRules.DeleteAt;
    //                            the server moves any other moment to the end of its day, server 18.1.0).
    //   Images                   the captures in the order the page shows them.
    //   Components               what CRT's component info window said of each component captured, as it was captured
    //                            (server 16.0.0) - the page shows it beside a capture seen large. Null from a CRT before it.
    //   Oscilloscopes            the oscilloscopes the captures were taken with, each once - its vendor and model, "Rigol |
    //                            DS1054Z" (server 16.1.0; owner request, 2026-11-28: "the oscilloscope brand and model should be
    //                            shown there"), shown under the board, each part bold. Null from a CRT before it, or with none known.
    // ###########################################################################################
    public sealed record CollectionContentRequest(
        string HardwareName,
        string BoardName,
        string? Region,
        string? Title,
        string? Description,
        IReadOnlyList<string>? ForumLinks,
        DateTimeOffset DeleteAtUtc,
        IReadOnlyList<CollectionImageEntry> Images,
        IReadOnlyList<CollectionComponent>? Components = null,
        IReadOnlyList<string>? Oscilloscopes = null);

    // ###########################################################################################
    // One capture: which pin it is of and what the oscilloscope was set to (read back from it, as a baseline stores them).
    // `PinoutSha256`: CRT's drawing of the component's pinout as its component info window showed it, the capture's pin
    // marked - a picture uploaded as the captures are (server 16.0.0). (CRT's own baseline for the pin went with server 16.0.0
    // - owner decision, 2026-11-27: "that is not relevant".) `Headline`: the capture's own, one line typed in CRT's collection
    // window (server 18.1.0; owner request, 2026-11-29: "For each image, then do have an editable headline") - shown over the
    // capture on its page; null for none, the page then heading it by its component.
    //
    // `RecordingSha256`: a DEEP CAPTURE's recording (owner request, 2026-12-03: "a possibility to do an image capture or a "deep capture"";
    // server 21.1.0), uploaded as the captures are - the page replays it, beginning with the view the capture's picture is drawn by
    // (`RecordingView`, CRT.Data's RecordingView as text; null as captured). Null for an image capture.
    // ###########################################################################################
    public sealed record CollectionImageEntry(
        string Sha256,
        string ComponentLabel,
        string? Pin,
        string? SignalName,
        string? ExpectedReading,
        string? TimePerDivision,
        string? VoltsPerDivision,
        string? TriggerLevel,
        string? Caption,
        DateTimeOffset? CapturedUtc,
        string? PinoutSha256 = null,
        string? Headline = null,
        string? RecordingSha256 = null,
        string? RecordingView = null);

    // ###########################################################################################
    // A COMPONENT AS CRT'S COMPONENT INFO WINDOW SHOWED IT (owner request, 2026-11-27: "show something like the component info
    // window from the CRT application ... to get some context for this specific component and pin") - its title ("U7 | VIC-II |
    // 6569"), category line ("IC | 6569 | DIP-40"), short description, what it is there for (plain text), and its pins as the
    // window lists them, of the region shown. Words only, shown on the page as typed (encoded).
    //
    // *** AND THE REST OF THE WINDOW, WITH ITS PINS TO PICK (owner request, 2026-11-29: "if possible then it works alike the
    // application, where I both dynamically can choose a pin from the table or the IC view. Also do show the other information
    // in component info window, like files and links for the component"; server 18.3.0). *** `PinoutAreas`: where each pin is
    // on the drawn pinout CRT pictured (CollectionImageEntry.PinoutSha256), as parts of the picture, so the page lets each be
    // pointed at and picked; `Replacements`, `Files` and `Links` as the window lists them. Null from a CRT before 18.3.0.
    // ###########################################################################################
    public sealed record CollectionComponent(
        string Label,
        string? Title,
        string? CategoryLine,
        string? Description,
        string? Purpose,
        IReadOnlyList<CollectionPin>? Pins,
        IReadOnlyList<CollectionPinArea>? PinoutAreas = null,
        IReadOnlyList<CollectionReplacement>? Replacements = null,
        IReadOnlyList<CollectionFile>? Files = null,
        IReadOnlyList<CollectionLink>? Links = null);

    // One pin as the window lists it: its number or name, its signal name, direction, KiCad net and expected oscilloscope
    // reading (several lines when its baselines differ).
    public sealed record CollectionPin(string Pin, string? Name, string? Direction, string? Net, string? Reading);

    // ###########################################################################################
    // Where pin `Pin` is on the drawn pinout - the part of it pointing at the pin picks, from its left edge and top, as parts
    // of the picture's width and height (0 to 1), so the page lays it over the picture whatever size it is shown at.
    // ###########################################################################################
    public sealed record CollectionPinArea(int Pin, double X, double Y, double Width, double Height);

    // A replacement part as the window lists it: "8500 - Drop-in replacement", and its note.
    public sealed record CollectionReplacement(string Title, string? Note);

    // ###########################################################################################
    // A file of the component as the window lists it: its name, the board's name for the file ("Datasheets/4164.pdf" - its
    // extension), and its bytes' checksum - the server links it where its own data trees store those bytes, and leaves out
    // one they do not (a draft's own).
    // ###########################################################################################
    public sealed record CollectionFile(string Name, string FileName, string Sha256);

    // A link of the component as the window lists it: its name and its address (http or https).
    public sealed record CollectionLink(string Name, string Url);

    // A collection taken or changed.
    public sealed record CollectionAnswer(
        string Id,
        string Url,
        DateTimeOffset CreatedUtc,
        DateTimeOffset DeleteAtUtc,
        int ImageCount);

    // A refusal: what was wrong, and - with 409 - the captures (by checksum) to upload before sending the collection again.
    public sealed record CollectionRefusalAnswer(
        IReadOnlyList<string> Errors,
        IReadOnlyList<string>? MissingImages = null);

    // A capture taken (PUT /api/collections/images/<sha256>) - its size, 0 by 0 for a recording.
    public sealed record CollectionImageUploadAnswer(
        string Sha256,
        int Width,
        int Height);
}
