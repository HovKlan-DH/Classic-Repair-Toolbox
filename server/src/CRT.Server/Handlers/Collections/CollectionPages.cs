using System.Net;
using System.Security.Cryptography;
using System.Text;
using CRT.Server.Handlers.Email;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // A SHARED COLLECTION'S PAGE (owner requests, 2026-11-25): what a forum reader opens from a link. Built by the server, so
    // a forum's link preview (which runs no script) gets its title and first picture (the og: tags).
    //
    //   - IT NAMES NOBODY: the board, the owner's title and words, the collection's id, the date it was shared and the date it
    //     is deleted (owner decision: "For the name of the collection I do not think any user identification should be shown
    //     at all"; "The collection page should also show date of creation and date of deletion").
    //   - IT SAYS WHERE IT COMES FROM: Classic Repair Toolbox, with a link to its project page.
    //   - EACH CAPTURE SEEN LARGE TELLS OF ITS COMPONENT as CRT's component info window did - its facts, its pins, and CRT's
    //     drawing of its pinout with the pin marked (InfoOf).
    //   - Every capture has its own anchor ("#U7-12") and its own address seen large ("#view.U7-12"), so a forum reply can
    //     point at one pin.
    //   - Its footer is "Report content" (ReportForm), which mails the administrators the page (CollectionReports).
    //
    // PURE: a collection in, a page out. Every word anybody typed is HTML-ENCODED here (Encode); the page's one style block and
    // its one small script - the viewer's keys, fixed text with nothing typed in it - are allowed by their hashes (StyleHash,
    // ScriptHash), and nothing else may run. Search engines are asked to keep nothing (noindex) - a
    // collection is reached through its link alone; the one list of them (List) is the administrator's alone.
    // ###########################################################################################
    public static class CollectionPages
    {
        // The collection as a person names it: its title, else its board.
        public static string NameOf(CollectionRecord collection) =>
            collection.Title ?? $"Oscilloscope captures of {collection.HardwareName} {collection.BoardName}";

        public static string BoardLine(CollectionRecord collection) =>
            $"{collection.HardwareName} - {collection.BoardName}" + (collection.Region is { } region ? $" ({region})" : string.Empty);

        // ###########################################################################################
        // THE PAGE'S HEADLINE IS ITS BOARD (owner request, 2026-11-29: "have "Board: .." as the first top-line headline (biggest
        // text), and do divide the hardware and board with a "|" and have both texts on each side with <b></b> but not the |.
        // Next line should show the headline from the collection"): "Board: <b>Commodore 64</b> | <b>250407 (PAL)</b>" - its
        // region, when it has one, with the board. Encoded.
        // ###########################################################################################
        public static string BoardHeadline(CollectionRecord collection) =>
            $"Board: <b>{Encode(collection.HardwareName)}</b> | " +
            $"<b>{Encode(collection.BoardName + (collection.Region is { } region ? $" ({region})" : string.Empty))}</b>";

        // "Oscilloscope: <b>Rigol</b> | <b>DS2202A</b>" - CRT names one by its brand and model with a "|" between them (CRT's
        // CollectionCaptures.OscilloscopeNameOf), each part bold; one named before that, "Rigol DS1054Z", is one part. Several are
        // listed after "Oscilloscopes:". Encoded.
        public static string OscilloscopeLine(IReadOnlyList<string> oscilloscopes) =>
            (oscilloscopes.Count == 1 ? "Oscilloscope: " : "Oscilloscopes: ") + string.Join(", ", oscilloscopes.Select(CollectionPages.PartsBold));

        // "Rigol DS2202A" for CRT's "Rigol | DS2202A" - its parts with a space between them, not encoded.
        public static string BrandAndModel(string oscilloscope) =>
            string.Join(" ", oscilloscope.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));

        // "A | B | C" with each part bold and the "|" between them not - every word encoded.
        private static string PartsBold(string text) =>
            string.Join(" | ", text.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(part => $"<b>{Encode(part)}</b>"));

        public static string ImageUrl(string siteBaseUrl, string id, string sha256) =>
            $"{CollectionRules.PageUrl(siteBaseUrl, id)}/{sha256}.png";

        public static string RecordingUrl(string siteBaseUrl, string id, string sha256) =>
            $"{CollectionRules.PageUrl(siteBaseUrl, id)}/{sha256}{OscilloscopeRecording.Extension}";

        // ###########################################################################################
        // THE PAGE OF A COLLECTION SHOWN.
        //
        // *** THE LOOK IS THE OWNER'S OSCILLOSCOPE NETWORK CAPTURE GALLERY'S (owner request, 2026-11-27: "find heavy inspiration in
        // my other project ... a nice dark view with nice UI functionalities"). *** A dark page under a frosted bar - CRT on the
        // left, the red "Will be deleted" badge in the middle, "Download all" on the right - then the board as the page's headline,
        // the oscilloscope and the collection's own headline under it (BoardHeadline), and the captures as a grid of THUMBNAILS,
        // each with its component, pin, headline and note, opening the VIEWER (Viewers) - nothing larger on the page itself (owner request, 2026-11-29: "on the index page of
        // a collection only show the thumbnails - it should not show the larger images below"; each capture had a section under
        // the grid until then). The viewer is the page's own CSS (:target), so it works with no script at all; the one small
        // script (Script, allowed by its hash) only adds the keys, the wheel, "Copy link" and keeping "Component info" open from
        // one capture to the next. (The comments went with the accounts for everybody - owner decision, 2026-11-28; CRT's own
        // baseline beside each capture on 2026-11-27 - owner decision: "that is not relevant".)
        // ###########################################################################################
        public static string Page(string siteBaseUrl, CollectionRecord collection, CollectionPageView? view = null)
        {
            view ??= CollectionPageView.SignedOut;

            string name = CollectionPages.NameOf(collection);
            IReadOnlyList<string> anchors = CollectionRules.AnchorsOf(collection.Images.Select(image => image.Entry).ToList());
            var body = new StringBuilder();

            body.Append("<section class=\"panel intro\">");
            body.Append($"<h1 class=\"board\">{CollectionPages.BoardHeadline(collection)}</h1>");

            // The oscilloscope right under the board, its brand and model each bold (owner requests, 2026-11-28: "the oscilloscope
            // brand and model should be shown there"; 2026-11-29: "below the headline of "Board: ..." the add the line with the
            // oscilloscope and its model: Oscilloscope: <b>Rigol</b> | <b>DS2202A</b>"), then the collection's own headline - the
            // bar over the page keeps the date it goes.
            if (collection.Oscilloscopes is { Count: > 0 } oscilloscopes)
                body.Append($"<p class=\"kit\">{CollectionPages.OscilloscopeLine(oscilloscopes)}</p>");

            if (collection.Title is { } title)
                body.Append($"<h2 class=\"headline\">{Encode(title)}</h2>");

            body.Append("<p class=\"facts\">")
                .Append($"Collection <code>{Encode(collection.Id)}</code>")
                .Append($" | Shared {Encode(CollectionRules.DateText(collection.CreatedUtc))}")
                .Append($" | {CollectionPages.Counted(collection.Images.Count, "capture")}")
                .Append("</p>");

            // No "Signed in as ... | All collections | Sign out" here (owner request, 2026-11-30: "When viewing a collection on web,
            // and I am the admin, then I do not want to see these texts and links") - "All collections" keeps it; the page shows
            // the administrator only the way to delete it.
            if (view.PageErrors.Count > 0)
                body.Append("<div class=\"errors\" role=\"alert\">" + string.Concat(view.PageErrors.Select(error => $"<p>{Encode(error)}</p>")) + "</div>");

            // Shown to the administrator alone, its sharing stopped (CollectionFlows.FindShownToAsync).
            if (view.Offline != CollectionOffline.No)
            {
                string offline = collection.OwnerKeyHash is null ? CollectionPages.OfflineSharingStoppedForGood : CollectionPages.OfflineSharingStopped;

                body.Append($"<div class=\"errors\" role=\"status\"><p>{Encode(offline)}</p></div>");
            }

            if (view.Viewer is { IsAdministrator: true })
                body.Append(CollectionPages.RemoveCollection(siteBaseUrl, collection, view));

            if (collection.Description is { } description)
                body.Append($"<p class=\"text\">{Encode(description)}</p>");

            if (collection.ForumLinks.Count > 0)
            {
                body.Append("<p class=\"discussion\">Discussion: ");
                body.Append(string.Join(" | ", collection.ForumLinks.Select(link =>
                    $"<a href=\"{Encode(link)}\" rel=\"nofollow ugc noopener noreferrer\">{Encode(CollectionPages.LinkText(link))}</a>")));
                body.Append("</p>");
            }

            body.Append("</section>");

            body.Append(CollectionPages.Gallery(siteBaseUrl, collection, anchors));
            CollectionPages.Viewers(body, siteBaseUrl, collection, anchors, view.FileUrl);

            // Its last day - it goes once that day has ended (CollectionRules.DeleteDateText; owner request, 2026-11-29).
            string middle =
                $"<div class=\"meta-line2\"><span class=\"badge-red\">Will be deleted <b>{Encode(CollectionRules.DeleteDateText(collection.DeleteAtUtc))}</b></span></div>";

            string actions = collection.Images.Count == 0
                ? string.Empty
                : $"<a class=\"btn\" href=\"{Encode(CollectionPages.DownloadUrl(siteBaseUrl, collection.Id))}\">" +
                  $"Download {CollectionPages.Counted(collection.Images.Count, "capture")}</a>";

            // A forum's link preview says what it is and nothing more - "shared with Classic Repair Toolbox" read as advertising
            // (owner request, 2026-11-29); og:site_name names CRT.
            string description2 =
                $"{collection.Images.Count} oscilloscope capture{(collection.Images.Count == 1 ? string.Empty : "s")} of " +
                $"{CollectionPages.BoardLine(collection)}.";

            var preview = new StringBuilder()
                .Append("<meta property=\"og:type\" content=\"website\">")
                .Append("<meta property=\"og:site_name\" content=\"Classic Repair Toolbox\">")
                .Append($"<meta property=\"og:title\" content=\"{Encode(name)}\">")
                .Append($"<meta property=\"og:description\" content=\"{Encode(description2)}\">")
                .Append($"<meta property=\"og:url\" content=\"{Encode(CollectionRules.PageUrl(siteBaseUrl, collection.Id))}\">");

            if (collection.Images.Count > 0)
            {
                CollectionImageRecord first = collection.Images[0];

                preview
                    .Append($"<meta property=\"og:image\" content=\"{Encode(CollectionPages.ImageUrl(siteBaseUrl, collection.Id, first.Entry.Sha256))}\">")
                    .Append($"<meta property=\"og:image:width\" content=\"{first.Width}\">")
                    .Append($"<meta property=\"og:image:height\" content=\"{first.Height}\">")
                    .Append("<meta name=\"twitter:card\" content=\"summary_large_image\">");
            }

            return CollectionPages.Layout(
                name, body.ToString(), preview.ToString(), middle: middle, actions: actions, panelled: false,
                footer: CollectionPages.ReportForm(siteBaseUrl, collection.Id),
                script: collection.Images.Any(image => image.Entry.RecordingSha256 is not null) ? CollectionReplay.Script : string.Empty);
        }

        // ###########################################################################################
        // "REPORT CONTENT" (owner request, 2026-11-30: 'change this to "If there is something on this page that should not be here,
        // then report it by a click [Report content]" - and then it should send an email to me'; "Something on this page that
        // should not be here? Mail <address> with its address." until then): the page's footer, a form posting to this service
        // (CollectionReports) - no script, and no mail address on the page to harvest. Only a collection's own page has it: the
        // others have nothing on them anybody put there.
        // ###########################################################################################
        public const string ReportLine = "If there is something on this page that should not be here, then report it by a click";

        public const string ReportButton = "Report content";

        public static string ReportUrl(string siteBaseUrl, string id) => $"{CollectionRules.PageUrl(siteBaseUrl, id)}/report";

        private static string ReportForm(string siteBaseUrl, string id) =>
            $"<form class=\"report\" method=\"post\" action=\"{Encode(CollectionPages.ReportUrl(siteBaseUrl, id))}\">" +
            $"<p>{Encode(CollectionPages.ReportLine)} <button type=\"submit\" class=\"report\">{CollectionPages.ReportButton}</button></p></form>";

        // ###########################################################################################
        // What the reader is answered (CollectionReports.ReportAsync) - the page reported and the way back to it, or why not.
        // Nothing of the reader is said or sent.
        // ###########################################################################################
        public const string ReportedTitle = "Thank you - the page is reported";

        public const string ReportedText =
            "The site's administrator has been mailed this page's link and will look at it. Nothing about you was sent with it.";

        public const string ToldAlreadyText =
            "The site's administrator was told about this page earlier today and will look at it - there is nothing more to do.";

        public const string NoMoreReportsTitle = "No more reports today";

        public const string NoMoreReportsText = "No more reports are taken from here today - try again tomorrow.";

        public const string ReportNotSentTitle = "The report was not sent";

        public const string ReportNotSentText = "The report could not be sent just now - nothing was reported. Try again in a moment.";

        public static string Reported(string siteBaseUrl, CollectionRecord collection, bool toldAlready) =>
            CollectionPages.Layout(
                CollectionPages.ReportedTitle,
                $"<p class=\"lead\">{Encode(toldAlready ? CollectionPages.ToldAlreadyText : CollectionPages.ReportedText)}</p>" +
                CollectionPages.BackToPage(siteBaseUrl, collection));

        public static string NoMoreReports(string siteBaseUrl, CollectionRecord collection) =>
            CollectionPages.Layout(
                CollectionPages.NoMoreReportsTitle,
                $"<p class=\"lead\">{Encode(CollectionPages.NoMoreReportsText)}</p>" + CollectionPages.BackToPage(siteBaseUrl, collection));

        public static string ReportNotSent(string siteBaseUrl, CollectionRecord collection) =>
            CollectionPages.Layout(
                CollectionPages.ReportNotSentTitle,
                $"<p class=\"lead\">{Encode(CollectionPages.ReportNotSentText)}</p>" + CollectionPages.BackToPage(siteBaseUrl, collection));

        private static string BackToPage(string siteBaseUrl, CollectionRecord collection) =>
            $"<p><a href=\"{Encode(CollectionRules.PageUrl(siteBaseUrl, collection.Id))}\">Back to the collection</a></p>";

        // "Download all" - every capture in one ZIP (CollectionPageEndpoints.DownloadAsync).
        public static string DownloadUrl(string siteBaseUrl, string id) => $"{CollectionRules.PageUrl(siteBaseUrl, id)}/download";

        // ###########################################################################################
        // "DOWNLOAD ALL" NOT MADE NOW (code review, 2026-12-07 - Security): so many ZIPs are made at once, one per internet
        // connection, and only while the disk keeps its reserve (ReservedDiskGate) - said in words, with the way back, as a 503.
        // The captures stay one click each on the page.
        // ###########################################################################################
        public const string DownloadNotNowTitle = "The download cannot be made just now";

        public const string DownloadBusyText =
            "Many collections are being downloaded at this moment. Try again in a minute - or download the captures one by one from the page.";

        public const string DownloadConnectionBusyText =
            "Your internet connection is downloading a collection already. Wait for it to finish, then try again.";

        public const string DownloadNoRoomText =
            "The server has no room to put the download together just now. Try again later - or download the captures one by one from the page.";

        public static string DownloadNotNow(string siteBaseUrl, CollectionRecord collection, GateRefusal why) =>
            CollectionPages.Layout(
                CollectionPages.DownloadNotNowTitle,
                $"<p class=\"lead\">{Encode(why switch
                {
                    GateRefusal.ConnectionBusy => CollectionPages.DownloadConnectionBusyText,
                    GateRefusal.NoRoom => CollectionPages.DownloadNoRoomText,
                    _ => CollectionPages.DownloadBusyText,
                })}</p>" + CollectionPages.BackToPage(siteBaseUrl, collection));

        // ###########################################################################################
        // THE GRID OF CAPTURES - THE PAGE'S ONLY PICTURES (owner requests, 2026-11-28: "it should not show any large images - only
        // the thumbnails"; 2026-11-29: "only show the thumbnails ... each thumbnail and image should show its headline and
        // description/note", then "U21 | VIC-II | 8566 / Pin 2 | A14 .. and then the text at the right-side (so it has two panels,
        // left and right)"): a card per capture, its thumbnail opening the viewer - the card holds the capture's anchor
        // ("#U7-12"), so a link to one lands on it - and under it two panels: on the left its component, each part bold - no link,
        // the thumbnail opens the viewer - and its pin; on the right its own headline and its note, a few lines of it (the viewer
        // shows it whole). Nothing typed, no right panel.
        // ###########################################################################################
        private static string Gallery(string siteBaseUrl, CollectionRecord collection, IReadOnlyList<string> anchors)
        {
            if (collection.Images.Count == 0)
                return "<section class=\"panel\"><p class=\"muted\">No captures.</p></section>";

            var html = new StringBuilder("<div class=\"grid\">");

            for (int i = 0; i < collection.Images.Count; i++)
            {
                CollectionImageEntry image = collection.Images[i].Entry;
                string where = CollectionRules.WhereOf(image);
                string viewer = CollectionPages.ViewerId(anchors[i]);

                html.Append($"<figure class=\"card\" id=\"{anchors[i]}\">")
                    .Append($"<a class=\"thumb\" href=\"#{viewer}\" aria-label=\"{Encode($"Open {where} large")}\">")
                    .Append($"<img class=\"thumb-img\" src=\"{Encode(CollectionPages.ImageUrl(siteBaseUrl, collection.Id, image.Sha256))}\" ")
                    .Append($"width=\"{collection.Images[i].Width}\" height=\"{collection.Images[i].Height}\" loading=\"lazy\" alt=\"{Encode($"Oscilloscope capture of {where}")}\">")
                    .Append(image.RecordingSha256 is null ? string.Empty : $"<span class=\"deep\">{CollectionPages.DeepCapture}</span>")
                    .Append("</a><figcaption class=\"caption\"><div class=\"cap-left\">")
                    .Append($"<div class=\"cap-title\">{CollectionPages.TitleOf(collection, image)}</div>");

                if (CollectionPages.PinLineOf(image) is { Length: > 0 } pinLine)
                    html.Append($"<div class=\"cap-sub\">{Encode(pinLine)}</div>");

                html.Append("</div>");

                if (CollectionPages.HasOwnHeadline(image) || image.Caption is not null)
                {
                    html.Append("<div class=\"cap-right\">");

                    if (CollectionPages.HasOwnHeadline(image))
                        html.Append($"<div class=\"cap-headline\">{Encode(image.Headline!.Trim())}</div>");

                    if (image.Caption is { } note)
                        html.Append($"<div class=\"cap-note\">{Encode(note)}</div>");

                    html.Append("</div>");
                }

                html.Append("</figcaption></figure>");
            }

            return html.Append("</div>").ToString();
        }

        // What a capture with a recording says on its thumbnail: seen large, it is replayed.
        public const string DeepCapture = "Deep capture";

        // A capture's own headline, typed in CRT's collection window (owner request, 2026-11-29: "For each image, then do have an
        // editable headline") - over its note, beside the component on its card and seen large.
        private static bool HasOwnHeadline(CollectionImageEntry image) => !string.IsNullOrWhiteSpace(image.Headline);

        // ###########################################################################################
        // ITS COMPONENT AS CRT'S COMPONENT INFO WINDOW TITLES IT, EACH PART BOLD (owner requests, 2026-11-28: "the component display
        // name as its headline - e.g. like this: "<b>U53</b> | <b>Dynamic RAM</b> | <b>4164</b>""; 2026-11-29: "For the large image,
        // then it should show "Component: <b>U21</b>""): its label alone for a capture CRT sent no facts of (one taken before
        // 2026-11-27). On its card, after "Component" seen large, and as "Component: ..." over its component info.
        // ###########################################################################################
        public static string ComponentLineOf(CollectionRecord collection, CollectionImageEntry image) =>
            "Component: " + CollectionPages.TitleOf(collection, image);

        private static string TitleOf(CollectionRecord collection, CollectionImageEntry image) =>
            collection.ComponentOf(image)?.Title is { } title && CollectionPages.PartsBold(title) is { Length: > 0 } parts
                ? parts
                : $"<b>{Encode(image.ComponentLabel)}</b>";

        // ###########################################################################################
        // Its pin and the signal on it, "|" between them (owner request, 2026-11-29: "Pin 2 | A14"): "Pin 2 | A14", "Pin 2", "A14" -
        // or nothing. Seen large it is the "Pin" row, "<b>2</b> | <b>A14</b>" (PinValueOf).
        // ###########################################################################################
        public static string PinLineOf(CollectionImageEntry image) =>
            image.Pin is { } pin && !string.IsNullOrWhiteSpace(pin)
                ? "Pin " + string.Join(" | ", CollectionPages.PinPartsOf(image))
                : string.Join(" | ", CollectionPages.PinPartsOf(image));

        private static string PinValueOf(CollectionImageEntry image) =>
            string.Join(" | ", CollectionPages.PinPartsOf(image).Select(part => $"<b>{Encode(part)}</b>"));

        private static IEnumerable<string> PinPartsOf(CollectionImageEntry image) =>
            new[] { image.Pin, image.SignalName }.Where(part => !string.IsNullOrWhiteSpace(part)).Select(part => part!.Trim());

        // ###########################################################################################
        // THE VIEWER - one per capture - opened by its id in the address (#view.U7-12), so a link to it opens the page with the
        // capture large; closed by any other ("#viewer.closed", no element's, so the page does not move) - which the script then
        // takes off the address again, leaving the page's own (owner request, 2026-11-29: "it adds "#viewer.closed" to the URL
        // address line ... it makes the URL look less clean so remove it"; without a script it stays). The ids hold a ".",
        // which a capture's anchor never does (letters, digits and "-" - CollectionRules.AnchorsOf), so none can be taken for
        // another. Previous and next go round, as the gallery's did - by LARGE AREAS of the picture (owner requests, 2026-11-27:
        // "click in a big part of the right-side for right-navigation and also big part of the left-side ... Same also for
        // up/down"; asked, "Top and bottom areas too"): its left and its top go back, its right and its bottom on, the middle
        // nothing, each saying "Previous image" or "Next image" (owner request, 2026-11-29) - and by the arrow keys and the wheel,
        // a capture a turn of it (Script). Under the picture its facts, its own headline and note, and its buttons (the footer
        // below); "Component info" opens what CRT's component info window said of its component in a popup (InfoOf); "Copy link"
        // copies the viewer's own address, nothing else (owner request, 2026-11-29: "it should not show a selection of link
        // options, as this is not required here" - "Link" offered a format each until then).
        // ###########################################################################################
        public const string ViewerClosed = "viewer.closed";

        public static string ViewerId(string anchor) => $"view.{anchor}";

        // A capture's own address - the page with it open in the viewer.
        public static string ViewerUrl(string siteBaseUrl, string id, string anchor) =>
            $"{CollectionRules.PageUrl(siteBaseUrl, id)}#{CollectionPages.ViewerId(anchor)}";

        // A capture saved from the viewer, or in "Download all"'s ZIP: its place on the page and its anchor - "001-U7-12.png".
        public static string CaptureFileName(int index, string anchor) =>
            $"{(index + 1).ToString("D3", System.Globalization.CultureInfo.InvariantCulture)}-{anchor}.png";

        // Written straight into the page's own builder - the viewers are most of a large page, and a copy of them made twice more.
        private static void Viewers(StringBuilder html, string siteBaseUrl, CollectionRecord collection, IReadOnlyList<string> anchors, Func<CollectionFile, string?>? fileUrl)
        {
            int count = collection.Images.Count;
            var components = new Dictionary<string, ComponentInfoParts>(StringComparer.OrdinalIgnoreCase);
            Func<CollectionFile, string?>? fileUrlOnce = CollectionPages.AskedOnce(fileUrl);

            for (int i = 0; i < count; i++)
            {
                CollectionImageEntry image = collection.Images[i].Entry;
                string where = CollectionRules.WhereOf(image) + (image.SignalName is { } signal ? $" - {signal}" : string.Empty);
                string picture = CollectionPages.ImageUrl(siteBaseUrl, collection.Id, image.Sha256);
                string? previous = count > 1 ? CollectionPages.ViewerId(anchors[(i - 1 + count) % count]) : null;
                string? next = count > 1 ? CollectionPages.ViewerId(anchors[(i + 1) % count]) : null;

                // Keyed as CollectionRecord.ComponentOf finds a component: its label, capitals aside.
                if (!components.TryGetValue(image.ComponentLabel, out ComponentInfoParts? parts))
                {
                    parts = ComponentInfoParts.Of(collection, image, anchors, fileUrlOnce);
                    components[image.ComponentLabel] = parts;
                }

                string info = CollectionPages.InfoOf(siteBaseUrl, collection, i, anchors, parts);

                html.Append($"<div class=\"modal\" id=\"{Encode(CollectionPages.ViewerId(anchors[i]))}\" role=\"dialog\" aria-modal=\"true\" aria-label=\"{Encode(where)}\">")
                    .Append($"<a class=\"backdrop\" href=\"#{CollectionPages.ViewerClosed}\" aria-label=\"Close\"></a>")
                    .Append("<div class=\"dialog\">")
                    .Append($"<a class=\"close\" href=\"#{CollectionPages.ViewerClosed}\" title=\"Close (Esc)\">&#215;</a>")
                    .Append("<div class=\"viewer\">")
                    .Append($"<div class=\"stage\"><img src=\"{Encode(picture)}\" loading=\"lazy\" alt=\"{Encode($"Oscilloscope capture of {CollectionRules.WhereOf(image)}")}\"></div>");

                // A deep capture is replayed AS IT IS OPENED by the page's second script (CollectionReplay; owner request, 2026-12-06: "it
                // should show the same interactive virtual oscilloscope" - a "Replay" button until then), over its picture: this line, in
                // the middle of the picture, says the recording is being read - or that it could not be - and carries what the script
                // reads. Not there without the script, the picture alone then.
                if (image.RecordingSha256 is { } recording)
                {
                    html.Append($"<div class=\"replay\" role=\"status\" data-recording=\"{Encode(CollectionPages.RecordingUrl(siteBaseUrl, collection.Id, recording))}\" ")
                        .Append($"data-view=\"{Encode(image.RecordingView)}\">")
                        .Append($"<span>{CollectionPages.ReadingRecording}</span></div>");
                }

                if (previous is not null && next is not null)
                {
                    html.Append($"<a class=\"zone zone-left prev\" href=\"#{Encode(previous)}\" title=\"{CollectionPages.PreviousImage}\"><span>&#8249;</span></a>")
                        .Append($"<a class=\"zone zone-right next\" href=\"#{Encode(next)}\" title=\"{CollectionPages.NextImage}\"><span>&#8250;</span></a>")
                        .Append($"<a class=\"zone zone-top prev\" href=\"#{Encode(previous)}\" title=\"{CollectionPages.PreviousImage}\" tabindex=\"-1\"></a>")
                        .Append($"<a class=\"zone zone-bottom next\" href=\"#{Encode(next)}\" title=\"{CollectionPages.NextImage}\" tabindex=\"-1\"></a>");
                }

                // ###########################################################################################
                // THE FOOTER AS THE OWNER DREW IT (2026-11-29, a picture of the viewer "have this information"): on the left the
                // facts, a name and its value bold on each line - "Component", "Pin", the settings read back (FactsOf);
                // in the middle its own headline and its note; on the right "Copy link" and "Download", "Component info" under
                // them (opening its popup - InfoOf). (Where it stood in the list, "1 / 4", is not in the picture, and went.)
                // ###########################################################################################
                html.Append("</div><div class=\"footer\">")
                    .Append(CollectionPages.FactsOf(collection, image))
                    .Append("<div class=\"m-text\">");

                if (CollectionPages.HasOwnHeadline(image))
                    html.Append($"<div class=\"m-headline\">{Encode(image.Headline!.Trim())}</div>");

                if (image.Caption is { } note)
                    html.Append($"<div class=\"m-note\">{Encode(note)}</div>");

                html.Append("</div><div class=\"actions\">")
                    .Append($"<button type=\"button\" class=\"btn\" data-copy=\"{Encode(CollectionPages.ViewerUrl(siteBaseUrl, collection.Id, anchors[i]))}\">{CollectionPages.CopyLink}</button>")
                    .Append($"<a class=\"btn\" href=\"{Encode(picture)}\" download=\"{Encode(CollectionPages.CaptureFileName(i, anchors[i]))}\">Download</a>");

                if (info.Length > 0)
                    html.Append($"<button type=\"button\" class=\"btn wide\" popovertarget=\"{Encode(CollectionPages.InfoId(anchors[i]))}\">{CollectionPages.ComponentInfo}</button>");

                html.Append("</div></div>")
                    .Append(info)
                    .Append("</div></div>");
            }
        }

        public const string ReadingRecording = "Reading the recording";

        public const string PreviousImage = "Previous image";

        public const string NextImage = "Next image";

        public const string CopyLink = "Copy link";

        // ###########################################################################################
        // The facts of a capture seen large, a line each - its name, its value bold: "Component" (its title's parts), "Pin" ("<b>2</b>
        // | <b>A14</b>"), "T/DIV", "V/DIV" and "Trigger level" - what was not read back, or is not known, left out. Encoded. Never
        // "Expected reading" (owner request, 2026-11-29: "this is not guaranteed to be true for the reading the user does") - what
        // the board's baselines expect of the pin is in its row of "Component info".
        // ###########################################################################################
        private static string FactsOf(CollectionRecord collection, CollectionImageEntry image)
        {
            var html = new StringBuilder("<table class=\"m-facts\"><tbody>");

            void Row(string name, string valueHtml) => html.Append($"<tr><th>{name}</th><td>{valueHtml}</td></tr>");

            void Value(string name, string? value)
            {
                if (!string.IsNullOrWhiteSpace(value))
                    Row(name, $"<b>{Encode(value.Trim())}</b>");
            }

            Row("Component", CollectionPages.TitleOf(collection, image));

            if (CollectionPages.PinValueOf(image) is { Length: > 0 } pin)
                Row("Pin", pin);

            Value("T/DIV", MicroSign.Shown(image.TimePerDivision));
            Value("V/DIV", MicroSign.Shown(image.VoltsPerDivision));
            Value("Trigger level", image.TriggerLevel);

            return html.Append("</tbody></table>").ToString();
        }

        // ###########################################################################################
        // "COMPONENT INFO" - WHAT CRT'S COMPONENT INFO WINDOW SAID OF THE CAPTURE'S COMPONENT, IN A POPUP OF ITS OWN (owner requests,
        // 2026-11-27: "show something like the component info window from the CRT application ... to get some context for this
        // specific component and pin"; asked, "Also the drawn pinout"; 2026-11-29: "Clicking "Component info" will show the
        // information (including the drawn IC) from component info window in a new popup"): the browser's own popover - opened by
        // its button under the picture with no script, closed by its "x", Escape or a click beside it, the address left as it is.
        // Its headline "Component: <b>U21</b> | ...", its category line, description and purpose, then CRT's own drawing of its
        // pinout with the capture's pin marked (a picture CRT uploaded - CollectionImageEntry.PinoutSha256) beside its pins, this
        // capture's highlighted. The script keeps it open from one capture to the next as the keys or the wheel go on. Every word
        // as CRT sent it, encoded. Empty - no button - when CRT sent nothing of it: a capture taken before CRT kept its component's
        // facts (2026-11-27).
        // ###########################################################################################
        public const string ComponentInfo = "Component info";

        // The popup's id - "info.U7-12": a "." no capture's anchor holds, as the viewer's.
        public static string InfoId(string anchor) => $"info.{anchor}";

        private static string InfoOf(
            string siteBaseUrl,
            CollectionRecord collection,
            int index,
            IReadOnlyList<string> anchors,
            ComponentInfoParts parts)
        {
            CollectionImageEntry image = collection.Images[index].Entry;
            CollectionComponent? component = parts.Component;

            if (component is null && image.PinoutSha256 is null)
                return string.Empty;

            string id = Encode(CollectionPages.InfoId(anchors[index]));
            IReadOnlyDictionary<int, string> capturesOfPins = parts.CapturesOfPins;
            int? pinShown = ComponentVocabulary.PinNumberOf(image.Pin);

            var html = new StringBuilder($"<div class=\"info\" id=\"{id}\" popover>")
                .Append($"<button type=\"button\" class=\"pop-close\" popovertarget=\"{id}\" popovertargetaction=\"hide\" title=\"Close (Esc)\">&#215;</button>");

            html.Append($"<h3>{CollectionPages.ComponentLineOf(collection, image)}</h3>");

            if (component?.CategoryLine is { } category)
                html.Append($"<p class=\"muted\">{Encode(category)}</p>");

            if (component?.Description is { } description)
                html.Append($"<p>{Encode(description)}</p>");

            if (component?.Purpose is { } purpose)
                html.Append($"<p class=\"text\">{Encode(purpose)}</p>");

            IReadOnlyList<CollectionPin> pins = component?.Pins ?? [];

            if (pins.Count > 0)
            {
                bool othersCaptured = capturesOfPins.Keys.Any(pin => pin != pinShown);

                // The drawing is named only where there is one to point at - a picture and the pins' places on it (code review,
                // 2026-11-29: a CRT before 18.3.0 sent no places, and the hint sent the reader to a drawing that did nothing).
                string? hint = image.PinoutSha256 is not null && component?.PinoutAreas is { Count: > 0 }
                    ? (othersCaptured ? CollectionPages.PickAPin : CollectionPages.PointAtAPin)
                    : (othersCaptured ? CollectionPages.OpenAPin : null);

                if (hint is not null)
                    html.Append($"<p class=\"facts pick-hint\">{hint}</p>");
            }

            html.Append("<div class=\"info-body\">");

            if (image.PinoutSha256 is { } pinout)
                html.Append(CollectionPages.DrawnPinout(siteBaseUrl, collection, image, pinout, parts, pinShown));

            if (pins.Count > 0)
            {
                bool nets = pins.Any(pin => pin.Net is not null);

                // No "Expected reading" column (owner request, 2026-11-30: "this might have been measured in a completely different
                // scenario") - CRT still sends each pin's, and it is kept, but nothing shows it.
                html.Append("<div class=\"pins-wrap\"><table class=\"pins\"><thead><tr><th>Pin</th><th>Name</th><th>Direction</th>")
                    .Append(nets ? "<th>Net</th>" : string.Empty)
                    .Append("</tr></thead><tbody>");

                for (int p = 0; p < pins.Count; p++)
                {
                    CollectionPin pin = pins[p];
                    int? number = parts.PinNumbers[p];

                    // The capture's pin as the drawing marks it - "2 [64K]" is the row "2" (code review, 2026-11-29: matched by its
                    // words alone, the row went unmarked and offered the capture already shown) - as ComponentVocabulary.IsSamePin.
                    bool here = image.Pin is { } pinOfCapture && !string.IsNullOrWhiteSpace(pinOfCapture) &&
                                (string.Equals(pin.Pin.Trim(), pinOfCapture.Trim(), StringComparison.OrdinalIgnoreCase) ||
                                 (number is int same && pinShown == same));
                    string? go = !here && number is int n && capturesOfPins.TryGetValue(n, out string? viewer) ? viewer : null;

                    var classes = new List<string>();

                    if (here)
                        classes.Add("here");

                    if (go is not null)
                        classes.Add("go");

                    html.Append("<tr")
                        .Append(classes.Count > 0 ? $" class=\"{string.Join(" ", classes)}\"" : string.Empty)
                        .Append(number is int pinNumber ? $" data-pin=\"{pinNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)}\"" : string.Empty)
                        .Append(go is not null ? $" data-go=\"#{Encode(go)}\"" : string.Empty)
                        .Append('>')
                        .Append(go is not null
                            ? $"<td><a href=\"#{Encode(go)}\" title=\"{Encode(CollectionPages.OpenCaptureOf(pin.Pin))}\">{Encode(pin.Pin)}</a></td>"
                            : $"<td>{Encode(pin.Pin)}</td>")
                        .Append($"<td>{Encode(pin.Name)}</td><td>{Encode(pin.Direction)}</td>")
                        .Append(nets ? $"<td>{Encode(pin.Net)}</td>" : string.Empty)
                        .Append("</tr>");
                }

                html.Append("</tbody></table></div>");
            }

            html.Append("</div>");

            html.Append(parts.RestOfTheWindow);

            return html.Append("</div>").ToString();
        }

        // Over the pins, what they do: one with a capture of its own opens it, as CRT's component info window goes to a pin's image.
        // With no drawing to point at, only that.
        public const string PickAPin = "Point at a pin in the drawing or the list to find it in both - a pin with a capture of its own opens it.";

        public const string PointAtAPin = "Point at a pin in the drawing or the list to find it in both.";

        public const string OpenAPin = "A pin with a capture of its own opens it.";

        private static string OpenCaptureOf(string pin) => $"Open the capture of pin {pin.Trim()}";

        // ###########################################################################################
        // WHAT "COMPONENT INFO" SHOWS THE SAME FOR EVERY CAPTURE OF ONE COMPONENT, WORKED OUT ONCE PER PAGE (code review, 2026-11-29,
        // Security: worked out per capture, a collection of 300 captures of one component with 300 pins and 300 places on its
        // drawing - all within CollectionRules - had every view look a pin's name up 27 million times, and check each of its files
        // on disk once per capture): its facts, each pin's number, the name of each number's first pin, the viewer of each pin's
        // first capture, and the rest of the window. Only what marks the capture's own pin is worked out per capture.
        // ###########################################################################################
        private sealed class ComponentInfoParts
        {
            public CollectionComponent? Component { get; private init; }

            public IReadOnlyDictionary<int, string> CapturesOfPins { get; private init; } = new Dictionary<int, string>();

            // Each of Component.Pins' numbers, in its order (ComponentVocabulary.PinNumberOf).
            public IReadOnlyList<int?> PinNumbers { get; private init; } = [];

            // The name of the first pin of each number - what a place on the drawing is called.
            public IReadOnlyDictionary<int, string?> PinNames { get; private init; } = new Dictionary<int, string?>();

            public string RestOfTheWindow { get; private init; } = string.Empty;

            public static ComponentInfoParts Of(
                CollectionRecord collection,
                CollectionImageEntry image,
                IReadOnlyList<string> anchors,
                Func<CollectionFile, string?>? fileUrl)
            {
                CollectionComponent? component = collection.ComponentOf(image);
                IReadOnlyList<CollectionPin> pins = component?.Pins ?? [];
                var numbers = new int?[pins.Count];
                var names = new Dictionary<int, string?>();

                for (int p = 0; p < pins.Count; p++)
                {
                    numbers[p] = ComponentVocabulary.PinNumberOf(pins[p].Pin);

                    if (numbers[p] is int number)
                        names.TryAdd(number, pins[p].Name);
                }

                return new ComponentInfoParts
                {
                    Component = component,
                    CapturesOfPins = CollectionPages.CapturesOfPins(collection, image.ComponentLabel, anchors),
                    PinNumbers = numbers,
                    PinNames = names,
                    RestOfTheWindow = component is null ? string.Empty : CollectionPages.RestOfTheWindow(component, fileUrl)
                };
            }
        }

        // Where a component's file is opened, asked once per file on a page - the same bytes listed by two components are looked
        // for on disk once.
        private static Func<CollectionFile, string?>? AskedOnce(Func<CollectionFile, string?>? fileUrl)
        {
            if (fileUrl is null)
                return null;

            var answers = new Dictionary<(string, string), string?>();

            return file =>
            {
                if (!answers.TryGetValue((file.Sha256, file.FileName), out string? url))
                {
                    url = fileUrl(file);
                    answers[(file.Sha256, file.FileName)] = url;
                }

                return url;
            };
        }

        // ###########################################################################################
        // Each pin of the component that has a capture in the collection, the viewer of its first - as CRT's component info
        // window goes to a pin's first image (owner request, 2026-11-29: "it works alike the application, where I both
        // dynamically can choose a pin from the table or the IC view"). "2 [64K]" is pin 2 (ComponentVocabulary.PinNumberOf).
        // ###########################################################################################
        private static IReadOnlyDictionary<int, string> CapturesOfPins(CollectionRecord collection, string label, IReadOnlyList<string> anchors)
        {
            var viewers = new Dictionary<int, string>();

            for (int i = 0; i < collection.Images.Count; i++)
            {
                CollectionImageEntry other = collection.Images[i].Entry;

                if (string.Equals(other.ComponentLabel.Trim(), label.Trim(), StringComparison.OrdinalIgnoreCase) &&
                    ComponentVocabulary.PinNumberOf(other.Pin) is int number)
                {
                    viewers.TryAdd(number, CollectionPages.ViewerId(anchors[i]));
                }
            }

            return viewers;
        }

        // ###########################################################################################
        // CRT'S DRAWING OF THE PINOUT, ITS PINS TO POINT AT AND PICK: the picture, and over it an SVG of the same size with a
        // rectangle where each pin is (CollectionComponent.PinoutAreas, parts of the picture - the SVG's 1000 by 1000 stretched
        // over it, so they land whatever size it is shown at). A rectangle lights up under the pointer, its row in the list with
        // it (Script); one of a pin with a capture of its own is a link to it. Drawn by attributes alone - the Content-Security-
        // Policy allows no style attribute. A CRT before 18.3.0 sent no areas: the picture alone.
        // ###########################################################################################
        private static string DrawnPinout(
            string siteBaseUrl,
            CollectionRecord collection,
            CollectionImageEntry image,
            string pinout,
            ComponentInfoParts parts,
            int? pinShown)
        {
            var html = new StringBuilder("<div class=\"pinout-wrap\">")
                .Append($"<img class=\"pinout\" src=\"{Encode(CollectionPages.ImageUrl(siteBaseUrl, collection.Id, pinout))}\" loading=\"lazy\" ")
                .Append($"alt=\"{Encode($"The pinout of {image.ComponentLabel}" + (image.Pin is { } marked ? $", pin {marked} marked" : string.Empty))}\">");

            IReadOnlyList<CollectionPinArea> areas = parts.Component?.PinoutAreas ?? [];

            if (areas.Count > 0)
            {
                html.Append("<svg class=\"pin-areas\" viewBox=\"0 0 1000 1000\" preserveAspectRatio=\"none\">");

                foreach (CollectionPinArea area in areas)
                {
                    string number = area.Pin.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    string? name = parts.PinNames.GetValueOrDefault(area.Pin);
                    string words = $"Pin {number}" + (string.IsNullOrWhiteSpace(name) ? string.Empty : $" | {name.Trim()}");
                    bool here = pinShown == area.Pin;
                    string? go = here ? null : parts.CapturesOfPins.GetValueOrDefault(area.Pin);

                    string rect =
                        $"<rect class=\"pin-area{(here ? " here" : string.Empty)}{(go is null ? string.Empty : " go")}\" data-pin=\"{number}\" " +
                        $"x=\"{Thousandths(area.X)}\" y=\"{Thousandths(area.Y)}\" width=\"{Thousandths(area.Width)}\" height=\"{Thousandths(area.Height)}\">" +
                        $"<title>{Encode(go is null ? words : $"{words} - {CollectionPages.OpenCaptureOf(number)}")}</title></rect>";

                    html.Append(go is null ? rect : $"<a href=\"#{Encode(go)}\">{rect}</a>");
                }

                html.Append("</svg>");
            }

            return html.Append("</div>").ToString();

            static string Thousandths(double part) =>
                Math.Round(Math.Clamp(part, 0, 1) * 1000, 1).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture);
        }

        // ###########################################################################################
        // THE REST OF CRT'S COMPONENT INFO WINDOW, IN ITS ORDER (owner request, 2026-11-29: "Also do show the other information in
        // component info window, like files and links for the component"): its replacement parts, its files - each a link where the
        // server's own data trees keep its bytes (CollectionFileLinks), left out where they do not, as nobody could open it - and
        // its links. A part with nothing in it has no heading.
        // ###########################################################################################
        private static string RestOfTheWindow(CollectionComponent component, Func<CollectionFile, string?>? fileUrl)
        {
            var html = new StringBuilder();

            if (component.Replacements is { Count: > 0 } replacements)
            {
                html.Append("<h4>Replacement parts</h4><ul class=\"info-list\">");

                foreach (CollectionReplacement replacement in replacements)
                {
                    html.Append("<li>")
                        .Append(replacement.Title.Length > 0 ? $"<b>{Encode(replacement.Title)}</b>" : string.Empty)
                        .Append(replacement.Note is { } note ? $"<div class=\"text\">{Encode(note)}</div>" : string.Empty)
                        .Append("</li>");
                }

                html.Append("</ul>");
            }

            List<(string Name, string Url)> files = (component.Files ?? [])
                .Select(file => (file.Name, Url: fileUrl?.Invoke(file)))
                .Where(file => file.Url is not null)
                .Select(file => (file.Name, file.Url!))
                .ToList();

            if (files.Count > 0)
            {
                html.Append("<h4>Component files</h4><ul class=\"info-list\">")
                    .Append(string.Concat(files.Select(file => $"<li><a href=\"{Encode(file.Url)}\" rel=\"noopener noreferrer\">{Encode(file.Name)}</a></li>")))
                    .Append("</ul>");
            }

            if (component.Links is { Count: > 0 } links)
            {
                html.Append("<h4>Component links</h4><ul class=\"info-list\">")
                    .Append(string.Concat(links.Select(link =>
                        $"<li><a href=\"{Encode(link.Url)}\" rel=\"nofollow ugc noopener noreferrer\">{Encode(link.Name.Length > 0 ? link.Name : CollectionPages.LinkText(link.Url))}</a></li>")))
                    .Append("</ul>");
            }

            return html.ToString();
        }

        // ###########################################################################################
        // *** A COLLECTION DELETED KEEPS ITS PAGE FOR GOOD (owner request, 2026-11-27: "replaced by a standard web page, explaining
        // the deletion period has passed etc. ... and do keep this page forever"). *** Its row stays in the database - only its
        // words and captures go (ICollectionStore.MarkDeletedAsync) - so the link a forum post holds answers years
        // later: what the page was, when and why it went, that it went on purpose, and what CRT is. It names nobody, as the
        // page did not.
        // ###########################################################################################
        public const string DeletedTitle = "This collection has been deleted";

        public const string DeletedWhatItWas =
            "This page showed an oscilloscope collection: captures of a vintage computer's signals, taken with Classic Repair " +
            "Toolbox and shared so that others could help read them.";

        public const string DeletedForGood =
            "This page stays here for good, so anybody following a link to it knows the collection went on purpose - and if you came " +
            "from a forum post, the discussion there may still say what was found.";

        public static string DeletedWhy(CollectionRecord collection)
        {
            string when = CollectionRules.DateText(collection.DeletedUtc ?? collection.DeleteAtUtc);

            return collection.DeletedReason switch
            {
                CollectionDeletedReasons.Expired =>
                    $"It was deleted on {when}, as the time it was shared for had passed. Whoever shares a collection chooses how long " +
                    "it stays online - a day, a week, a month or a year from the last time it was shared - and when that time is up, " +
                    "its captures go.",
                CollectionDeletedReasons.Owner =>
                    $"Whoever shared it deleted it on {when}, and its captures went with it.",
                CollectionDeletedReasons.Administrator =>
                    $"It was taken down by the site's administrator on {when}, and its captures went with it.",
                _ => $"It was deleted on {when}."
            };
        }

        public static string Deleted(CollectionRecord collection) =>
            CollectionPages.Layout(
                CollectionPages.DeletedTitle,
                $"<p class=\"lead\">{Encode(CollectionPages.DeletedWhatItWas)}</p>" +
                $"<p>{Encode(CollectionPages.DeletedWhy(collection))}</p>" +
                $"<p>{Encode(CollectionPages.DeletedForGood)}</p>" +
                $"<p class=\"facts\">Collection <code>{Encode(collection.Id)}</code></p>" +
                CollectionPages.WhatCrtIs(),
                middle: "<div class=\"meta-line2\"><span class=\"badge-red badge-large\">Deleted " +
                        $"<b>{Encode(CollectionRules.DateText(collection.DeletedUtc ?? collection.DeleteAtUtc))}</b></span></div>");

        // ###########################################################################################
        // ITS OWNER STOPPED SHARING IT (migration 0028) - what everybody but its owner and the administrator sees: nothing of it,
        // and that the page may come back under this same link.
        // ###########################################################################################
        public const string SharingStoppedTitle = "This collection is not shared at the moment";

        public const string SharingStoppedText =
            "Whoever shared it has stopped sharing it for now, so its captures are not shown. If they share it again, it comes " +
            "back under this same link - so try it again later.";

        // ###########################################################################################
        // ONE NO KEY OWNS - shared with an account before server 17.0.0, its sharing stopped then or by migration 0032 (its account
        // locked): nobody can share it again, so it says it stays offline until it goes (code review, 2026-11-28: it promised it
        // might come back).
        // ###########################################################################################
        public static string SharingStoppedForGood(CollectionRecord collection) =>
            $"Its sharing was stopped, so its captures are not shown, and it stays so until it is deleted on " +
            $"{CollectionRules.DeleteDateText(collection.DeleteAtUtc)}.";

        private static string SharingStoppedTextOf(CollectionRecord collection) =>
            collection.OwnerKeyHash is null ? CollectionPages.SharingStoppedForGood(collection) : CollectionPages.SharingStoppedText;

        public static string SharingStopped(CollectionRecord collection) =>
            CollectionPages.Layout(
                CollectionPages.SharingStoppedTitle,
                $"<p class=\"lead\">{Encode(CollectionPages.SharingStoppedTextOf(collection))}</p>" +
                $"<p class=\"facts\">Collection <code>{Encode(collection.Id)}</code></p>" +
                CollectionPages.WhatCrtIs(),
                middle: "<div class=\"meta-line2\"><span class=\"badge-grey badge-large\">Not shared at the moment</span></div>");

        // What Classic Repair Toolbox is, for a reader who knows nothing of it.
        private static string WhatCrtIs() =>
            "<h2>What is Classic Repair Toolbox?</h2>" +
            "<p>A free program that helps hobbyists repair vintage computers - schematics, component data and oscilloscope " +
            "baselines for Commodore, Amstrad and ZX Spectrum boards, and the captures of your own oscilloscope beside them. " +
            $"<a href=\"{Encode(EmailTemplates.CrtDownloadUrl)}\">Download it</a>.</p>";

        // A collection whose sharing was stopped, as the administrator - the one reader who still sees it - sees it.
        public const string OfflineSharingStopped =
            "Not shared: whoever shared it stopped sharing it, so only you see this page. \"Share\" in their CRT brings it back " +
            "under this same link.";

        // The same, of one no key owns (shared with an account before server 17.0.0): no CRT can bring it back.
        public const string OfflineSharingStoppedForGood =
            "Not shared: its sharing was stopped before collections were shared without an account (or its account was locked), " +
            "so only you see this page - and no CRT can share it again. It goes at its deletion date, or when you delete it.";

        // ###########################################################################################
        // "DO NOT ALLOW IT TO BE SHARED AGAIN" ON A COLLECTION DELETED ALREADY (CollectionFlows.DeleteFromWebAsync; code review,
        // 2026-12-07): its captures went with it, so nothing could be blocked - said in words, with the way back to the list,
        // never the list as if it had been done.
        // ###########################################################################################
        public const string NothingBlockedTitle = "Nothing could be blocked";

        public static string NothingBlocked(string siteBaseUrl) =>
            CollectionPages.Layout(
                CollectionPages.NothingBlockedTitle,
                $"<p class=\"lead\">{Encode(CollectionFlows.DeletedAlreadyNothingBlocked)}</p>" +
                $"<p><a href=\"{Encode(CollectionPages.ListPath(siteBaseUrl))}\">All collections</a></p>");

        public static string NotFound() =>
            CollectionPages.Layout(
                "There is no such collection",
                "<p>Check that the whole link was copied - a collection's address ends in its 12-character id.</p>");

        public static string NotSetUp() =>
            CollectionPages.Layout("Collections are not available", $"<p>{Encode(CollectionFlows.NotSetUp)}</p>");

        // ###########################################################################################
        // "ALL COLLECTIONS" - THE ADMINISTRATOR'S LIST (CollectionListFlows; owner decision, 2026-11-28: "I (as web admin) still
        // want to be able to see all collections, so I can control it looks correct"): every collection not deleted, newest
        // first, each a link to its page - where it is deleted. Nobody else gets a list.
        //
        // *** A TABLE, ONE COLLECTION A LINE, UNDER THE COUNTS AND THE CHART (owner request, 2026-11-29: "a little more condensed;
        // one collection per line and maybe in a table format, as this is more easy to overview with many collections" - its
        // headline, hardware and board, oscilloscope, images, views and deletion date, "You can decide the order of the fields";
        // "some kind of total counters ... active ones and deleted ones. Maybe also some graphs showing created collections per
        // day"). *** First every collection counted (Totals), then the new ones per day (CollectionChart, 30, 90 or 365 days),
        // then the table: what it is about first - its headline, linking to its page, its hardware, board and oscilloscope - then
        // its numbers, then its dates.
        // ###########################################################################################
        public const string ListTitle = "All collections";

        public const string NotSharedFlag = "Not shared - offline";

        public const string NoHeadline = "No headline";

        // In pages of CollectionListFlows.PerPage, every one reachable by "Older collections" (code review, 2026-11-28: the newest
        // 500 alone hid every older one): counted while it all fits on the first, else numbered. `totals` and `perDay` null: no
        // counts and no chart.
        public static string List(
            string siteBaseUrl,
            CollectionViewer viewer,
            string? csrf,
            IReadOnlyList<CollectionRecord> all,
            int page = 1,
            bool hasOlder = false,
            CollectionTotals? totals = null,
            IReadOnlyList<CollectionsOnDay>? perDay = null)
        {
            ArgumentNullException.ThrowIfNull(all);

            var body = new StringBuilder();
            string badge = $"<span class=\"badge\">{CollectionPages.AdministratorBadge}</span>";
            int days = perDay?.Count ?? DailyBarChart.Ranges[0];

            body.Append(CollectionPages.SignedInLine(siteBaseUrl, viewer, csrf, CollectionPages.ListPath(siteBaseUrl)));

            if (totals is not null)
                body.Append(CollectionPages.Totals(totals));

            if (perDay is not null)
                body.Append(CollectionPages.PerDay(siteBaseUrl, perDay, page));

            body.Append(page == 1 && !hasOlder
                ? $"<h2>Every collection ({all.Count}) {badge}</h2>"
                : $"<h2>Every collection, newest first - page {page} {badge}</h2>");

            body.Append(all.Count == 0 ? "<p class=\"muted\">None.</p>" : CollectionPages.Rows(siteBaseUrl, all));

            if (page > 1 || hasOlder)
            {
                var links = new List<string>();

                if (page > 1)
                    links.Add($"<a href=\"{Encode(CollectionPages.ListLink(siteBaseUrl, page - 1, days))}\">Newer collections</a>");

                if (hasOlder)
                    links.Add($"<a href=\"{Encode(CollectionPages.ListLink(siteBaseUrl, page + 1, days))}\">Older collections</a>");

                body.Append($"<p class=\"facts\">{string.Join(" | ", links)}</p>");
            }

            return CollectionPages.Layout(CollectionPages.ListTitle, $"<div class=\"list\">{body}</div>", kind: CollectionPages.ListKind);
        }

        // The list at a page and a chart range - "/collections/?page=2&days=90", what is as it starts left out.
        public static string ListLink(string siteBaseUrl, int page, int days)
        {
            var query = new List<string>();

            if (page > 1)
                query.Add($"page={page.ToString(System.Globalization.CultureInfo.InvariantCulture)}");

            if (days != DailyBarChart.Ranges[0])
                query.Add($"days={days.ToString(System.Globalization.CultureInfo.InvariantCulture)}");

            // The first page with the first range is the list's own address, or "Newer collections" from page 2 read "?page=1".
            if (query.Count == 0 && page == 1)
                query.Add("page=1");

            return $"{CollectionPages.ListPath(siteBaseUrl)}?{string.Join("&", query)}";
        }

        // ###########################################################################################
        // EVERY COLLECTION EVER SHARED, COUNTED - a tile each: all of them, the active ones (and of those how many are offline),
        // the deleted ones and why they went, the captures the active ones show, every page view. Whichever page of the list.
        // ###########################################################################################
        private static string Totals(CollectionTotals totals)
        {
            static string Number(long value) => value.ToString("N0", System.Globalization.CultureInfo.InvariantCulture);

            static string Tile(string label, long value, string sub) =>
                $"<div class=\"stat\"><div class=\"stat-label\">{label}</div><div class=\"stat-value\">{Number(value)}</div>" +
                (sub.Length == 0 ? string.Empty : $"<div class=\"stat-sub\">{sub}</div>") + "</div>";

            var deleted = new List<string>();

            if (totals.Expired > 0)
                deleted.Add($"{Number(totals.Expired)} expired");

            if (totals.ByOwner > 0)
                deleted.Add($"{Number(totals.ByOwner)} by whoever shared {(totals.ByOwner == 1 ? "it" : "them")}");

            if (totals.ByAdministrator > 0)
                deleted.Add($"{Number(totals.ByAdministrator)} by you");

            return "<div class=\"stats\">" +
                   Tile("Collections", totals.All, "ever shared") +
                   Tile("Active", totals.Active, totals.NotShared > 0 ? $"{Number(totals.NotShared)} not shared - offline" : string.Empty) +
                   Tile("Deleted", totals.Deleted, string.Join(" | ", deleted)) +
                   Tile("Images", totals.Captures, "in the active ones") +
                   Tile("Page views", totals.Views, "every collection, deleted ones too") +
                   "</div>";
        }

        // ###########################################################################################
        // THE NEW COLLECTIONS PER DAY (CollectionChart), the range picked over it - the one shown in bold - how many in all under
        // it, and the days with any as a table for whoever cannot point at the bars.
        // ###########################################################################################
        private static string PerDay(string siteBaseUrl, IReadOnlyList<CollectionsOnDay> perDay, int page)
        {
            int days = perDay.Count;
            int total = perDay.Sum(day => day.Count);

            string ranges = string.Join(" | ", DailyBarChart.Ranges.Select(range =>
                range == days
                    ? $"<b>{range} days</b>"
                    : $"<a href=\"{Encode(CollectionPages.ListLink(siteBaseUrl, page, range))}\">{range} days</a>"));

            var html = new StringBuilder("<section class=\"per-day\">")
                .Append($"<h2>New collections per day <span class=\"range\">{ranges}</span></h2>")
                .Append($"<div class=\"chart-wrap\">{CollectionChart.Svg(perDay)}</div>")
                .Append("<p class=\"facts\">")
                .Append(total == 0
                    ? $"None in the last {days} days."
                    : $"{DailyBarChart.Counted(total, "new collection", "new collections")} in the last {days} days.")
                .Append(" A collection is counted on the day it was first shared, in UTC - a deleted one too.</p>");

            if (total > 0)
            {
                html.Append("<details class=\"days-table\"><summary>The days with any, as a table</summary><table><thead><tr><th>Day</th>")
                    .Append("<th class=\"num\">New collections</th></tr></thead><tbody>");

                foreach (CollectionsOnDay day in perDay.Where(day => day.Count > 0).Reverse())
                {
                    html.Append($"<tr><td>{Encode(DailyBarChart.DayWords(day.Day))}</td>")
                        .Append($"<td class=\"num\">{day.Count.ToString("N0", System.Globalization.CultureInfo.InvariantCulture)}</td></tr>");
                }

                html.Append("</tbody></table></details>");
            }

            return html.Append("</section>").ToString();
        }

        // What the administrator's own lines are marked with.
        public const string AdministratorBadge = "Administrator";

        private const string ListKind = "Oscilloscope collections";

        // The list asked for by anybody else: it is the administrator's, and the way in back to it.
        public static string ListSignedOut(string siteBaseUrl)
        {
            string signIn = CollectionPages.SignInBackTo(siteBaseUrl, CollectionPages.ListPath(siteBaseUrl));

            return CollectionPages.Layout(
                CollectionPages.ListTitle,
                $"<p>The list of every collection is the site's administrator's. <a href=\"{Encode(signIn)}\">Sign in</a> as the administrator to see it.</p>",
                kind: CollectionPages.ListKind);
        }

        // The list's address, and its path on the site as a sign-in returns to it ("/crt-test/collections/" on the test instance).
        public static string ListUrl(string siteBaseUrl) => $"{siteBaseUrl.TrimEnd('/')}{CollectionRoutes.PagePath}/";

        public static string ListPath(string siteBaseUrl) => $"{Accounts.WebSessions.PathOf(siteBaseUrl)}{CollectionRoutes.PagePath}/";

        // ###########################################################################################
        // The table - a collection a line: its headline (a link to its page; one with none says so), its hardware, its board and
        // region, its oscilloscopes a line each, its images, its page views, the day it was first shared and its last day - a
        // date to come, as its page's badge says it (code review, 2026-11-28: "Deleted on" read as gone). Every word encoded.
        // ###########################################################################################
        public static readonly IReadOnlyList<string> ListColumns =
            ["Headline", "Hardware", "Board", "Oscilloscope", "Images", "Views", "Shared", "Deletion date"];

        private static string Rows(string siteBaseUrl, IEnumerable<CollectionRecord> collections)
        {
            static bool IsNumber(string column) => column is "Images" or "Views";

            var html = new StringBuilder("<div class=\"table-wrap\"><table class=\"collections\"><thead><tr>");

            foreach (string column in CollectionPages.ListColumns)
                html.Append(IsNumber(column) ? $"<th class=\"num\">{column}</th>" : $"<th>{column}</th>");

            html.Append("</tr></thead><tbody>");

            foreach (CollectionRecord collection in collections)
            {
                string page = Encode(CollectionRules.PageUrl(siteBaseUrl, collection.Id));

                html.Append("<tr><td class=\"headline-cell\">")
                    .Append(collection.Title is { } title
                        ? $"<a href=\"{page}\">{Encode(title)}</a>"
                        : $"<a class=\"muted\" href=\"{page}\">{CollectionPages.NoHeadline}</a>");

                // Its owner stopped sharing it - offline to everybody but the administrator (migration 0028).
                if (collection.IsSharingStopped)
                    html.Append($" <span class=\"flag\">{CollectionPages.NotSharedFlag}</span>");

                string board = collection.BoardName + (collection.Region is { } region ? $" ({region})" : string.Empty);
                IReadOnlyList<string> oscilloscopes = collection.Oscilloscopes ?? [];

                // A name broken over two lines ("SDS1104X-" / "E") reads as two; the headline takes what room is left.
                // An oscilloscope as "Rigol DS2202A" (owner request, 2026-11-29: "do not divide this with an "|" - just show "Brand
                // Model"") - CRT names one "Rigol | DS2202A" (CollectionPages.OscilloscopeLine bolds each part on the page).
                html.Append($"</td><td class=\"nowrap\">{Encode(collection.HardwareName)}</td><td class=\"nowrap\">{Encode(board)}</td><td class=\"nowrap\">")
                    .Append(oscilloscopes.Count == 0
                        ? "<span class=\"muted\">-</span>"
                        : string.Join("<br>", oscilloscopes.Select(oscilloscope => Encode(CollectionPages.BrandAndModel(oscilloscope)))))
                    .Append($"</td><td class=\"num\">{collection.ImageCount.ToString("N0", System.Globalization.CultureInfo.InvariantCulture)}</td>")
                    .Append($"<td class=\"num\">{collection.ViewCount.ToString("N0", System.Globalization.CultureInfo.InvariantCulture)}</td>")
                    .Append($"<td class=\"date\">{Encode(CollectionRules.DateText(collection.CreatedUtc))}</td>")
                    .Append($"<td class=\"date\">{Encode(CollectionRules.DeleteDateText(collection.DeleteAtUtc))}</td></tr>");
            }

            return html.Append("</tbody></table></div>").ToString();
        }

        private static string Counted(int count, string what) => $"{count} {what}{(count == 1 ? string.Empty : "s")}";

        // Who is signed in and the way out - on "All collections" alone (owner request, 2026-11-30: not over a collection's page).
        // The form carries its token (WebSessions.Csrf) and where to come back to.
        private static string SignedInLine(string siteBaseUrl, CollectionViewer viewer, string? csrf, string returnPath) =>
            "<form class=\"signedin\" method=\"post\" action=\"" +
            Encode(Accounts.AccountPages.Link(Accounts.AccountPages.BaseUrl(siteBaseUrl), "sign-out")) + "\">" +
            $"Signed in as <b>{Encode(viewer.DisplayName)}</b> | " +
            CollectionPages.Hidden("csrf", csrf) +
            CollectionPages.Hidden("return", returnPath) +
            "<button type=\"submit\" class=\"link\">Sign out</button></form>";

        // ###########################################################################################
        // THE ADMINISTRATOR TAKES A COLLECTION DOWN (step 4) - asked first, as a page of its own state (?remove=1), then a form
        // posting to this service. Its page then says it was removed; its captures go. Whoever shared it deletes their own in
        // CRT, which keeps its window in step with the server - so the web offers it to the administrator alone.
        //
        // *** "DO NOT ALLOW IT TO BE SHARED AGAIN" (owner request, 2026-11-30: "an option of NOT allowing the user to reshare this
        // again, as it might then have violated something"). *** Unchecked as it is asked, so a delete is what it always was;
        // checked (the form's "forGood"), its key and its captures are refused from then on (CollectionFlows.DeleteFromWebAsync).
        // ###########################################################################################
        public const string RemoveQuestion =
            "Delete this collection for everybody? Its page will then say it was removed, and its captures go.";

        public const string ForGoodChoice = "Do not allow it to be shared again";

        public const string ForGoodExplained =
            "Its captures are then refused whoever shares them, and so is this collection from the computer that shared it.";

        private static string RemoveCollection(string siteBaseUrl, CollectionRecord collection, CollectionPageView view)
        {
            string page = CollectionRules.PageUrl(siteBaseUrl, collection.Id);

            if (!view.RemovingCollection)
            {
                return $"<p class=\"admin\"><span class=\"badge\">{CollectionPages.AdministratorBadge}</span> " +
                       $"<a href=\"{Encode(page + "?remove=1")}\">Delete this collection</a></p>";
            }

            return $"<form class=\"admin\" method=\"post\" action=\"{Encode(page + "/delete")}\">" +
                   $"<p>{Encode(CollectionPages.RemoveQuestion)}</p>" +
                   $"<p class=\"choice\"><label><input type=\"checkbox\" name=\"forGood\" value=\"1\"> {Encode(CollectionPages.ForGoodChoice)}</label>" +
                   $"<span class=\"facts\">{Encode(CollectionPages.ForGoodExplained)}</span></p>" +
                   CollectionPages.Hidden("csrf", view.Csrf) +
                   "<p class=\"actions\"><button type=\"submit\" class=\"danger\">Delete collection</button> " +
                   $"<a href=\"{Encode(page)}\">Keep it</a></p></form>";
        }

        // The sign-in page, coming back to `path` on this site (WebSessions.ReturnPath decides it may).
        public static string SignInBackTo(string siteBaseUrl, string path) =>
            Accounts.AccountPages.Link(Accounts.AccountPages.BaseUrl(siteBaseUrl), "sign-in") + "?return=" + Uri.EscapeDataString(path);

        private static string Hidden(string name, string? value) => $"<input type=\"hidden\" name=\"{name}\" value=\"{Encode(value)}\">";

        // The page's path on the site, as a sign-in returns to it ("/crt-test/collections/<id>" on the test instance).
        public static string PagePath(string siteBaseUrl, string id) =>
            $"{Accounts.WebSessions.PathOf(siteBaseUrl)}{CollectionRoutes.PagePath}/{id}";

        // A forum link as shown: its host and path, no scheme - CollectionRules', which bounds what the page writes by it.
        private static string LinkText(string link) => CollectionRules.LinkTextOf(link);

        // ###########################################################################################
        // Every page of collections: the frosted bar - CRT on the left, `middle` (HTML) in the middle, `actions` (HTML) on the
        // right - then the page. `panelled`: the title and `body` in one panel; else `body` is the page's own panels. `footer`
        // (HTML): the page's footer - a collection's own page has "Report content" there; the others none.
        // ###########################################################################################
        private static string Layout(
            string title,
            string body,
            string head = "",
            string kind = "Oscilloscope collection",
            string middle = "",
            string actions = "",
            bool panelled = true,
            string footer = "",
            string script = "")
        {
            return "<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">" +
                "<meta name=\"robots\" content=\"noindex, nofollow\">" +
                $"<title>{Encode(title)} - Classic Repair Toolbox</title>" +
                head +
                $"<style>{CollectionPages.Css}</style></head><body id=\"top\">" +
                "<header class=\"topbar\">" +
                // CRT's project page (owner request, 2026-11-27), not the site's front page.
                $"<div class=\"brand\"><a class=\"brand-title\" href=\"{Encode(EmailTemplates.CrtProjectUrl)}\">Classic Repair Toolbox</a>" +
                $"<div class=\"brand-sub\">{Encode(kind)}</div></div>" +
                $"<div class=\"meta\">{middle}</div>" +
                $"<div class=\"header-actions\">{actions}</div>" +
                "</header>" +
                "<main class=\"container\">" +
                (panelled ? $"<section class=\"panel\"><h1>{Encode(title)}</h1>{body}</section>" : body) +
                "</main>" +
                // No "Shared with Classic Repair Toolbox ... Download it" any more (owner request, 2026-11-29: "this is
                // advertising") - the name in the top left corner leads to the project.
                (footer.Length == 0 ? string.Empty : $"<footer>{footer}</footer>") +
                $"<script>{CollectionPages.Script}</script>" +
                (script.Length == 0 ? string.Empty : $"<script>{script}</script>") +
                "</body></html>";
        }

        private static string Encode(string? text) => WebUtility.HtmlEncode(text ?? string.Empty);

        // ###########################################################################################
        // The page's one style block - the owner's capture gallery's look (Page says it): a dark slate page lit from its top
        // left, a frosted bar, light rounded cards that lift under the pointer, the viewer. Its hash goes into the
        // Content-Security-Policy, which allows no other style. A phone gets the bar stacked and not fixed.
        // ###########################################################################################
        public const string Css =
            ":root{--bg0:#eef3f9;--bg1:#303841;--card:#e3e6ea;--card2:#f4f6f8;--text:#0f172a;--muted:#475467;" +
            "--border:rgba(15,23,42,.12);--border2:rgba(15,23,42,.18);--link:#075985;--red:#bc5454;--go:#497f54;--diff:#fff3cd;" +
            "--shadow:0 12px 30px rgba(15,23,42,.18);--radius:14px;--topbar-h:74px}" +
            "*{box-sizing:border-box}html{scroll-padding-top:calc(var(--topbar-h) + 16px)}" +
            "body{margin:0;min-height:100vh;color:var(--text);font:16px/1.5 ui-sans-serif,system-ui,-apple-system,\"Segoe UI\",Roboto,Arial,sans-serif;" +
            "background:radial-gradient(900px 480px at 20% 0%,#dfeaf9 0%,var(--bg1) 55%),linear-gradient(180deg,var(--bg1),var(--bg0));background-attachment:fixed}" +
            "body:has(.modal:target){overflow:hidden}a{color:var(--link)}" +
            ".topbar{position:fixed;top:0;left:0;right:0;z-index:50;height:var(--topbar-h);padding:0 20px;display:grid;grid-template-columns:1fr auto 1fr;" +
            "align-items:center;gap:14px;background:rgba(255,255,255,.72);border-bottom:1px solid var(--border);backdrop-filter:blur(10px);-webkit-backdrop-filter:blur(10px)}" +
            ".brand{grid-column:1;justify-self:start;display:flex;flex-direction:column;gap:2px;min-width:0}" +
            ".brand-title{font-size:20px;font-weight:750;letter-spacing:.2px;line-height:1.15;white-space:nowrap;color:var(--text);text-decoration:none}" +
            ".brand-title:hover{text-decoration:underline}.brand-sub{font-size:14px;color:var(--muted);line-height:1.15;white-space:nowrap}" +
            ".meta{grid-column:2;justify-self:center;display:flex;flex-direction:column;align-items:center;gap:4px;text-align:center;white-space:nowrap;font-size:12px;color:var(--muted)}" +
            ".meta-line2{font-size:14px}.header-actions{grid-column:3;justify-self:end;display:flex;align-items:center;gap:10px}" +
            ".badge-red,.badge-grey{display:inline-block;padding:.35em .65em;font-size:.85em;line-height:1.1;border-radius:.375rem;color:#fff;" +
            "border:1px solid rgba(0,0,0,.08);box-shadow:0 1px 2px rgba(0,0,0,.1)}.badge-red{background:var(--red)}.badge-grey{background:#5b6472}" +
            ".badge-large{font-size:1.3em;padding:.45em .8em}" +
            ".btn{display:inline-flex;align-items:center;justify-content:center;text-decoration:none;border:1px solid rgba(2,132,199,.25);" +
            "background:rgba(2,132,199,.12);color:var(--link);padding:8px 12px;border-radius:10px;font-weight:650;white-space:nowrap}" +
            ".btn:hover{border-color:rgba(2,132,199,.38);background:rgba(2,132,199,.16)}" +
            ".container{max-width:1200px;margin:0 auto;padding:calc(var(--topbar-h) + 18px) 18px 10px}" +
            ".panel{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);box-shadow:var(--shadow);padding:18px 22px;margin:0 0 18px}" +
            "h1{font-size:1.5em;margin:0 0 6px;line-height:1.25}h2{font-size:1.15em;margin:0 0 10px}h3{font-size:1em;margin:0 0 8px}p{margin:0 0 12px}" +
            "h1.board{font-size:1.75em;font-weight:400;margin:0 0 2px}h1.board b{font-weight:750}" +
            "h2.headline{font-size:1.25em;font-weight:650;margin:10px 0;overflow-wrap:anywhere}" +
            ".lead{font-size:1.1em}.facts{color:var(--muted);font-size:.9em}.muted{color:var(--muted)}" +
            "code{font-size:.95em;background:rgba(2,132,199,.08);border:1px solid rgba(2,132,199,.18);padding:1px 6px;border-radius:999px;color:var(--link)}" +
            ".text{white-space:pre-wrap;overflow-wrap:anywhere}.discussion{overflow-wrap:anywhere}" +
            ".kit{margin:0 0 8px;font-size:1.15em;overflow-wrap:anywhere}" +
            // A card is wide enough for its two panels under the thumbnail - three to a row on a wide screen.
            ".grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:16px;margin:0 0 18px}" +
            ".card{margin:0;background:var(--card);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;box-shadow:var(--shadow);" +
            "transition:transform 140ms ease,box-shadow 140ms ease,border-color 140ms ease}" +
            ".card:hover{transform:translateY(-2px);box-shadow:0 16px 38px rgba(15,23,42,.26);border-color:var(--border2)}" +
            ".thumb{display:block;padding:12px 12px 0}" +
            ".thumb-img{display:block;width:100%;height:auto;aspect-ratio:5/3;object-fit:contain;background:#0b1220;border-radius:12px;" +
            "border:1px solid rgba(15,23,42,.18);box-shadow:inset 0 0 0 1px rgba(255,255,255,.35),0 8px 18px rgba(15,23,42,.18)}" +
            // Under the thumbnail two panels: the component and its pin on the left, its own headline and note on the right.
            ".caption{display:flex;align-items:flex-start;gap:12px;padding:10px 12px 14px;font-size:13px;color:var(--text);border-top:1px solid var(--border);margin-top:12px}" +
            ".cap-left{flex:0 1 auto;min-width:0;max-width:55%}.cap-left:only-child{max-width:none}" +
            ".cap-right{flex:1 1 0;min-width:0;padding-left:12px;border-left:1px solid var(--border)}" +
            ".cap-title{display:block;line-height:1.25;overflow-wrap:anywhere;color:var(--text)}" +
            ".cap-sub{display:block;margin-top:4px;font-size:12px;color:var(--muted);overflow-wrap:anywhere}" +
            ".cap-headline{font-weight:700;line-height:1.25;overflow-wrap:anywhere;margin-bottom:3px}" +
            ".cap-note{font-size:12px;line-height:1.35;color:var(--text);white-space:pre-wrap;overflow-wrap:anywhere;" +
            "display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:5;line-clamp:5;overflow:hidden}" +
            ".flag{display:inline-block;font-size:.75em;font-weight:600;color:var(--red);border:1px solid var(--red);border-radius:10px;padding:0 8px;vertical-align:middle}" +
            ".badge{display:inline-block;font-size:.75em;font-weight:600;color:#fff;background:var(--link);border-radius:10px;padding:0 8px;vertical-align:middle}" +
            "figure{margin:0}.signedin{font-size:.9em;color:var(--muted);margin:0 0 12px}" +
            ".actions{font-size:.9em;margin:4px 0 0}" +
            "button{padding:6px 14px;font:inherit;color:#fff;background:var(--go);border:0;border-radius:8px;cursor:pointer}" +
            "button.danger{background:var(--red)}button.link{padding:0;color:var(--link);background:none;text-decoration:underline;border-radius:0}" +
            ".errors{border:1px solid var(--red);color:#8f2f2f;background:rgba(188,84,84,.08);border-radius:8px;padding:8px 12px;margin:8px 0}.errors p{margin:0}" +
            // "All collections": the counts as tiles, the chart of new collections per day, then the table, a collection a line.
            ".list h2{margin-top:24px}" +
            ".stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:14px 0 0}" +
            ".stat{background:var(--card2);border:1px solid var(--border);border-radius:12px;padding:10px 14px}" +
            ".stat-label{font-size:13px;color:var(--muted)}.stat-value{font-size:28px;font-weight:650;line-height:1.2}" +
            ".stat-sub{font-size:12px;color:var(--muted);overflow-wrap:anywhere}" +
            ".range{float:right;font-size:13px;font-weight:400}.range b{font-weight:700}" +
            ".chart-wrap{overflow-x:auto;background:var(--card2);border:1px solid var(--border);border-radius:12px;padding:8px 6px;margin:0 0 8px}" +
            "svg.chart{display:block;width:100%;min-width:640px;height:auto}" +
            ".chart .gridline{stroke:rgba(15,23,42,.10);stroke-width:1}.chart .axis{stroke:rgba(15,23,42,.35);stroke-width:1}" +
            ".chart text{font-size:12px;fill:var(--muted);font-variant-numeric:tabular-nums}" +
            ".chart .bar{fill:#2a78d6}.chart .hit{fill:transparent}" +
            ".chart .day:hover .hit{fill:rgba(42,120,214,.12)}.chart .day:hover .bar{fill:#1d5fae}" +
            ".days-table{margin:0 0 6px;font-size:13px}.days-table summary{cursor:pointer;color:var(--link)}" +
            ".days-table table{border-collapse:collapse;margin:6px 0 0}.days-table td,.days-table th{padding:2px 14px 2px 0;text-align:left}" +
            ".table-wrap{overflow-x:auto;margin:0 0 12px}" +
            "table.collections{border-collapse:collapse;width:100%;font-size:14px}" +
            ".collections th{text-align:left;font-size:12px;font-weight:600;color:var(--muted);padding:6px 8px;border-bottom:1px solid var(--border2);white-space:nowrap}" +
            ".collections td{padding:6px 8px;border-top:1px solid var(--border);vertical-align:top}" +
            ".collections tbody tr:first-child td{border-top:0}.collections tbody tr:hover td{background:rgba(255,255,255,.5)}" +
            ".collections .headline-cell{min-width:200px;overflow-wrap:anywhere}" +
            ".num{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}.date,.nowrap{white-space:nowrap}" +
            ".collections th.num,.days-table .num{text-align:right}" +
            ".admin{margin:0 0 12px;padding:8px 12px;border:1px dashed var(--border2);border-radius:8px}.admin p{margin:0 0 6px}" +
            "footer{max-width:1164px;width:calc(100% - 36px);margin:0 auto 28px;padding:10px 22px;color:var(--muted);font-size:.85em;" +
            "background:rgba(255,255,255,.72);border:1px solid var(--border);border-radius:var(--radius)}footer p{margin:4px 0}" +
            // "Report content" - quiet, the footer's own size, so it reads as part of the sentence.
            "form.report{margin:0}button.report{padding:2px 10px;margin-left:4px;font-size:1em;background:#5b6472}button.report:hover{background:#4a5260}" +
            // The administrator's "Do not allow it to be shared again", its explanation under it.
            ".admin .choice label{font-weight:600;cursor:pointer}.admin .choice .facts{display:block;margin:2px 0 0 22px}" +
            ".modal{display:none;position:fixed;inset:0;z-index:2000}.modal:target{display:block}" +
            ".backdrop{position:absolute;inset:0;background:rgba(15,23,42,.6)}" +
            ".dialog{position:relative;width:85vw;max-width:1600px;height:92vh;margin:4vh auto;display:flex;flex-direction:column;" +
            "background:rgba(255,255,255,.94);border:1px solid var(--border);border-radius:16px;box-shadow:0 26px 70px rgba(15,23,42,.36);overflow:hidden}" +
            ".close{position:absolute;top:10px;right:10px;z-index:1;width:40px;height:40px;display:grid;place-items:center;border-radius:12px;" +
            "border:1px solid var(--border);background:rgba(255,255,255,.9);color:var(--text);font-size:22px;line-height:1;text-decoration:none}" +
            ".close:hover{border-color:var(--border2)}" +
            ".viewer{position:relative;flex:1 1 auto;display:grid;grid-template:minmax(0,1fr)/minmax(0,1fr);min-height:0;min-width:0}" +
            ".zone{position:absolute;z-index:1;display:flex;align-items:center;color:rgba(15,23,42,.7);text-decoration:none;transition:background 120ms ease}" +
            ".zone span{display:grid;place-items:center;width:44px;height:44px;padding-bottom:4px;border-radius:50%;font-size:34px;line-height:1;" +
            "color:var(--text);background:rgba(255,255,255,.82);border:1px solid var(--border2);box-shadow:0 4px 14px rgba(0,0,0,.35)}" +
            ".zone:hover span{background:#fff}" +
            ".zone-left{left:0;top:0;bottom:0;width:30%;justify-content:flex-start;padding-left:16px}" +
            ".zone-right{right:0;top:0;bottom:0;width:30%;justify-content:flex-end;padding-right:16px}" +
            ".zone-top{left:30%;right:30%;top:0;height:28%}.zone-bottom{left:30%;right:30%;bottom:0;height:28%}" +
            ".zone-left:hover{background:linear-gradient(90deg,rgba(15,23,42,.14),transparent)}" +
            ".zone-right:hover{background:linear-gradient(270deg,rgba(15,23,42,.14),transparent)}" +
            ".zone-top:hover{background:linear-gradient(180deg,rgba(15,23,42,.12),transparent)}" +
            ".zone-bottom:hover{background:linear-gradient(0deg,rgba(15,23,42,.12),transparent)}" +
            // "Component info": the browser's popover, over everything, its own close in its top right corner. Hidden until open
            // in every browser - one that knows no popover shows nothing rather than all of it under the picture.
            ".info{display:none;width:min(1000px,94vw);max-height:88vh;overflow:auto;margin:auto;padding:18px 22px;color:var(--text);background:var(--card2);" +
            "border:1px solid var(--border2);border-radius:14px;box-shadow:0 26px 70px rgba(15,23,42,.45);font-size:14px}" +
            ".info:popover-open{display:block}.info::backdrop{background:rgba(15,23,42,.45)}" +
            ".info h3{font-size:1.15em;font-weight:400;margin:0 0 4px;padding-right:48px}.info p{margin:0 0 8px}" +
            ".pop-close{position:absolute;top:12px;right:12px;width:38px;height:38px;display:grid;place-items:center;padding:0;border-radius:10px;" +
            "border:1px solid var(--border);background:#fff;color:var(--text);font-size:22px;line-height:1}.pop-close:hover{border-color:var(--border2)}" +
            ".info-body{display:flex;flex-wrap:wrap;align-items:flex-start;gap:18px;margin-top:12px}" +
            // CRT's drawing of the pinout at its own size, never larger, and the SVG of its pins stretched over it exactly.
            ".pinout-wrap{position:relative;flex:0 0 auto;max-width:min(460px,100%);line-height:0;border-radius:8px;border:1px solid var(--border);overflow:hidden}" +
            ".info .pinout{display:block;max-width:100%;max-height:70vh;width:auto;height:auto}" +
            ".pin-areas{position:absolute;inset:0;width:100%;height:100%}" +
            ".pin-area{fill:transparent;stroke:none}.pin-area.lit,.pin-area:hover{fill:rgba(42,120,214,.22)}.pin-area.go{cursor:pointer}" +
            ".pins-wrap{flex:1 1 340px;min-width:0}" +
            ".pins tr.lit td{background:rgba(42,120,214,.14)}.pins tr.go{cursor:pointer}.pins tr.go a{font-weight:700}" +
            ".pick-hint{margin:8px 0 0}" +
            ".info h4{font-size:.95em;margin:16px 0 6px;padding-top:10px;border-top:1px solid var(--border)}" +
            ".info-list{margin:0;padding:0 0 0 18px}.info-list li{margin:0 0 4px;overflow-wrap:anywhere}" +
            ".pins{border-collapse:collapse;width:100%;font-size:13px}" +
            ".pins th,.pins td{text-align:left;padding:3px 6px;border-bottom:1px solid var(--border);vertical-align:top}" +
            ".pins th{color:var(--muted);font-weight:600}.pins tr.here td{background:var(--diff);font-weight:700}" +
            ".stage{display:grid;grid-template:minmax(0,1fr)/minmax(0,1fr);place-items:center;padding:14px;min-height:0;min-width:0;overflow:hidden;" +
            "background:radial-gradient(900px 600px at 30% 20%,rgba(14,165,233,.14),transparent 60%),linear-gradient(180deg,rgba(2,6,23,.06),rgba(2,6,23,.02))}" +
            ".stage img{width:100%;height:100%;object-fit:contain;border-radius:12px;background:#0b1220;border:1px solid rgba(15,23,42,.22);" +
            "box-shadow:inset 0 0 0 1px rgba(255,255,255,.25),0 18px 45px rgba(15,23,42,.24)}" +
            // The viewer's footer as the owner drew it: the facts on the left, the headline and note in the middle, the buttons
            // on the right - "Component info" across both under them.
            ".modal .footer{display:grid;grid-template-columns:auto minmax(0,1fr) auto;align-items:start;gap:12px 28px;padding:12px 16px;" +
            "border-top:1px solid var(--border);color:var(--text);font-size:14px}" +
            ".m-facts{border-collapse:collapse;line-height:1.3}.m-facts th{text-align:right;font-weight:400;padding:0 14px 0 0;white-space:nowrap;vertical-align:top}" +
            ".m-facts td{padding:0;vertical-align:top;overflow-wrap:anywhere}" +
            ".m-text{text-align:center;max-height:7.2em;overflow:auto}" +
            ".m-headline{font-weight:750;line-height:1.3;overflow-wrap:anywhere}" +
            ".m-note{line-height:1.3;white-space:pre-wrap;overflow-wrap:anywhere}" +
            ".modal .actions{display:grid;grid-template-columns:auto auto;gap:8px;margin:0;font-size:13px}.modal .actions .wide{grid-column:1/-1}" +
            "button.btn{font:inherit;font-weight:650;cursor:pointer}" +
            // A deep capture: its badge on the thumbnail, "Reading the recording" in the middle of the picture while the script reads it - there
            // once the script is - and the replay over the picture (CollectionReplay.js): its controls over the graph - the viewer's own "x" at their right - its readings under
            // it, and what it triggers on under them. The look "Bench", as CRT's own screen (the owner's pick of six, 2026-12-03). Each name is beside
            // its value, or over it on a narrower window - by the window's width alone and never wrapped, or a longer value would move the graph.
            ".thumb{position:relative}.deep{position:absolute;left:22px;top:22px;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:650;color:#ffe14a;" +
            "background:rgba(0,0,0,.86);border:1px solid rgba(255,225,74,.55)}" +
            ".replay{display:none;position:absolute;z-index:2;left:50%;top:50%;transform:translate(-50%,-50%);max-width:60%;padding:10px 22px;text-align:center;" +
            "border-radius:16px;color:#ffe14a;background:rgba(0,0,0,.86);border:1px solid rgba(255,225,74,.55);font-weight:650;box-shadow:0 6px 22px rgba(0,0,0,.4)}" +
            ".replays .replay{display:block}" +
            ".close{z-index:5}.scope{position:absolute;inset:0;z-index:3;display:grid;grid-template:auto minmax(0,1fr) auto auto/minmax(0,1fr);color:#fff;background:#000}" +
            ".scope-screen{width:100%;height:100%;min-width:0;min-height:0;display:block;touch-action:none;cursor:crosshair;outline:none}.scope-screen.grab{cursor:ns-resize}" +
            ".scope-controls{display:grid;grid-template-columns:repeat(3,minmax(0,1fr)) minmax(0,1.45fr) minmax(0,1fr);gap:8px;padding:10px 60px 4px 12px}" +
            // "Trigger type": the word for the kind triggered on, and three kinds, each drawn as an oscilloscope draws it, the one triggered on
            // framed in the trigger's color - wider than the other controls, as on CRT's own screen (ScopePanelGeometry), and here so far that
            // "Trigger type" is whole beside the word and the kinds at 1500 px, where the names first stand beside their values. The kinds stay
            // on one line beside the name and the word, the name cut short before the word; where the names stand over their values, under them.
            ".scope-kinds{display:flex;align-items:center;gap:2px 6px;min-width:0;min-height:40px;padding:2px 8px;border:1px solid #3d464e;border-radius:6px;background:#1c2126}" +
            ".scope-kind-label{display:flex;align-items:center;gap:6px;flex:1 1 0;min-width:0}" +
            ".scope-kind-label .scope-name{flex:1 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}" +
            ".scope-kind-word{flex:none;margin-right:4px;font-size:16px;color:#ff9a3c;white-space:nowrap}" +
            ".scope-kind{display:inline-flex;align-items:center;justify-content:center;width:32px;height:26px;padding:0;background:transparent;border:1px solid transparent;border-radius:5px}" +
            ".scope-kind:hover{background:#333b43}.scope-kind.on{border-color:#ff9a3c}" +
            ".scope-kind canvas{width:18px;height:14px}" +
            ".scope-ctl{display:grid;grid-template-columns:minmax(0,1fr) 30px;min-height:40px;border:1px solid #3d464e;border-radius:6px;overflow:hidden;background:#1c2126}" +
            ".scope-ctl-mid,.scope-read div{display:flex;justify-content:space-between;align-items:center;gap:0 8px;min-width:0;overflow:hidden;padding:2px 10px;line-height:1.2;white-space:nowrap}" +
            ".scope-ctl-mid{font-size:16px;font-variant-numeric:tabular-nums}" +
            ".scope-level b{color:#ff9a3c}.scope-volts b,.scope-zero b,.scope-read dd{color:#ffe14a}" +
            ".scope-name{font-size:13px;color:#c3cad0}.scope-btn{padding:5px 12px;color:#fff;background:#1c2126;border:1px solid #3d464e;border-radius:6px;font-size:14px}" +
            ".scope-btn:hover{background:#333b43}.scope-ctl .scope-btn{padding:0;border:0;border-radius:0;background:#262c32;font-size:10px;line-height:1}.scope-ctl .scope-btn:hover{background:#3d464e}" +
            ".scope-arrows{display:grid;grid-template-rows:1fr 1fr;border-left:1px solid #3d464e}.scope-arrows .scope-btn+.scope-btn{border-top:1px solid #3d464e}" +
            ".scope-read{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:8px;margin:0;padding:4px 12px 10px}" +
            ".scope-read div{min-height:38px;border:1px solid #3d464e;border-radius:6px;background:#1c2126}.scope-read.selected div{border-color:#5ab4ff}" +
            ".scope-read dt{font-size:13px;color:#c3cad0}.scope-read dd{margin:0;font-size:16px;font-weight:700;font-variant-numeric:tabular-nums}" +
            ".scope-bar{display:flex;flex-wrap:wrap;align-items:center;gap:8px;padding:8px 12px 10px;border-top:1px solid #3d464e}" +
            ".scope-width{display:inline-flex;flex-wrap:wrap;align-items:center;gap:8px}.scope-width[hidden]{display:none}.scope-width b{min-width:56px;text-align:center;font-size:14px}" +
            ".scope-btn.on{color:#ff9a3c;border-color:#ff9a3c}" +
            ".scope-line{flex:1 1 200px;min-width:0;text-align:center;font-size:13px;color:#c3cad0}" +
            // Over its value below 1500 px: on one line, a 1200 px window cut "0.75V" to "0" and "1.15233 MHz" to "1.15233 M" (2026-12-04).
            "@media (max-width:1499px){.scope-ctl-mid,.scope-read div{flex-direction:column;justify-content:center;align-items:flex-start}.scope-line{order:9;flex-basis:100%;min-height:1.6em}" +
            ".scope-kinds{flex-wrap:wrap}.scope-kind-label{flex-basis:100%}}" +
            "@media (max-width:720px){.scope{padding-top:46px}.scope-controls{grid-template-columns:1fr 1fr;gap:6px;padding:8px 10px 2px}.scope-ctl-mid{font-size:15px}" +
            ".scope-read{grid-template-columns:repeat(3,minmax(0,1fr));gap:6px;padding:2px 10px 8px}.scope-read div{padding:2px 8px}.scope-read dt{font-size:12px}.scope-read dd{font-size:15px}.scope-line{min-height:3.2em}}" +
            "@media (max-width:720px){.topbar{position:static;height:auto;grid-template-columns:1fr;justify-items:center;padding:10px 14px;gap:8px}" +
            ".brand,.meta,.header-actions{grid-column:1;justify-self:center;align-items:center;text-align:center}.meta{white-space:normal}" +
            ".container{padding:14px 10px 6px}html{scroll-padding-top:12px}.panel{padding:14px}" +
            "footer{width:calc(100% - 20px)}.dialog{width:96vw;height:96vh;margin:2vh auto}.zone span{width:34px;height:34px;font-size:26px}" +
            ".modal .footer{grid-template-columns:minmax(0,1fr);justify-items:center}.m-facts{margin:0 auto}" +
            ".caption{flex-direction:column}.cap-left{max-width:none}.cap-right{padding-left:0;border-left:0}}";

        public static readonly string StyleHash =
            "sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionPages.Css)));

        // ###########################################################################################
        // THE PAGE'S ONE SCRIPT - what the viewer cannot do in CSS (owner requests, 2026-11-27): Esc closes it - or, "Component
        // info" open, only that, which the browser does; Left and Up go to the previous capture, Right and Down to the next, and so
        // does the WHEEL, never over the component's facts, nor over a note long enough to scroll (code review, 2026-11-29: the
        // rest of a long note was out of reach of the wheel); "Copy link" puts its data-copy on the clipboard, saying
        // "Copied"; "Component info" open on one capture stays open on the next - kept as WANTED open until the reader closes it,
        // so a capture with none in between does not end it (code review, 2026-11-29), and with it open Up and Down scroll it while
        // it can scroll; and a viewer closed leaves the page's own address
        // - "#viewer.closed" closes it, and is then taken off again (owner request, 2026-11-29: "it makes the URL look less clean");
        // and in "Component info" a pin pointed at in the drawing or the list lights up in both, and a row of a pin with a capture
        // of its own opens it wherever it is clicked (owner request, 2026-11-29: "it works alike the application") - its number is
        // the link without the script; and a click beside "Component info" only closes it (code review, 2026-11-29: the browser
        // closes a popover on such a click and lets the click through, so it went on to the next capture, or closed the viewer,
        // whatever lay under it) - its own button aside, which opens and closes it, and only the click of that very press (a swipe
        // that ends in no click arms nothing). Nothing else: the viewer itself is CSS (:target) and the popup the browser's (popover), both working without it. Fixed
        // text, nothing anybody typed in it - the words copied are the button's attribute, encoded on the page - and allowed by its
        // hash alone (ScriptHash). The address is REPLACED, so the keys and the wheel leave no trail of captures for "Back".
        //
        // *** THE WHEEL GOES A CAPTURE A TURN OF IT, AS CRT'S COMPONENT INFO WINDOW GOES THROUGH ITS IMAGES (owner request,
        // 2026-11-29: "If I scroll now an entire scrolldown with the wheel, it will only scroll one image" - one step every 350 ms
        // until then). *** A mouse's turn is a wheel event of 50 pixels or more in every browser (a line counted as 33, a page as
        // 600), and steps at once; a touchpad's many small ones are added up, a capture every 120 pixels, the sum started again
        // after a pause or a turn the other way.
        // ###########################################################################################
        public const string Script =
            "(function(){var sum=0,last=0,pop=null,closed=\"#viewer.closed\";" +
            "function open(){return document.querySelector(\".modal:target\");}" +
            "function shut(){location.replace(closed);history.replaceState(null,\"\",location.pathname+location.search);}" +
            "function go(m,s){var l=m.querySelector(s);if(!l)return false;var h=l.getAttribute(\"href\");if(h===closed)shut();else location.replace(h);return true;}" +
            "document.addEventListener(\"keydown\",function(e){var m=open();if(!m||e.altKey||e.ctrlKey||e.metaKey)return;" +
            "if(pop&&e.key===\"Escape\")return;" +
            "if(e.target.closest&&e.target.closest(\"input,textarea\")&&e.key!==\"Escape\")return;" +
            "if(pop&&(e.key===\"ArrowDown\"||e.key===\"ArrowUp\")&&pop.scrollHeight>pop.clientHeight){pop.scrollBy(0,e.key===\"ArrowDown\"?60:-60);e.preventDefault();return;}" +
            "var s=e.key===\"Escape\"?\".close\":(e.key===\"ArrowRight\"||e.key===\"ArrowDown\")?\".next\":(e.key===\"ArrowLeft\"||e.key===\"ArrowUp\")?\".prev\":null;" +
            "if(s&&go(m,s))e.preventDefault();});" +
            "document.addEventListener(\"wheel\",function(e){var m=open();if(!m||e.ctrlKey||e.deltaY===0)return;" +
            "if(e.target.closest&&e.target.closest(\".info\"))return;" +
            "var n=e.target.closest&&e.target.closest(\".m-text\");if(n&&n.scrollHeight>n.clientHeight)return;e.preventDefault();" +
            "var d=e.deltaY*(e.deltaMode===1?33:e.deltaMode===2?600:1),now=Date.now();" +
            "if(now-last>300||(d>0)!==(sum>0))sum=0;last=now;" +
            "if(Math.abs(d)>=50){sum=0;go(m,d>0?\".next\":\".prev\");return;}" +
            "sum+=d;if(Math.abs(sum)>=120){go(m,sum>0?\".next\":\".prev\");sum=0;}},{passive:false});" +
            "var eat=0,at=null;document.addEventListener(\"pointerdown\",function(e){var t=e.target;" +
            "eat=pop&&t.closest&&!pop.contains(t)&&!t.closest(\"[popovertarget]\")?Date.now():0;at=eat?t:null;},true);" +
            "document.addEventListener(\"pointercancel\",function(){eat=0;},true);" +
            "document.addEventListener(\"click\",function(e){var t=e.target;" +
            "if(eat&&Date.now()-eat<1500&&at&&(at===t||at.contains(t)||t.contains(at))){eat=0;e.preventDefault();e.stopPropagation();}else eat=0;},true);" +
            "var want=false,moving=false;" +
            "document.addEventListener(\"beforetoggle\",function(e){var t=e.target;if(!t.classList||!t.classList.contains(\"info\"))return;" +
            "if(e.newState===\"open\")want=true;else if(!moving)want=false;},true);" +
            "document.addEventListener(\"toggle\",function(e){var t=e.target;if(!t.classList||!t.classList.contains(\"info\"))return;" +
            "if(e.newState===\"open\")pop=t;else if(pop===t)pop=null;},true);" +
            "window.addEventListener(\"hashchange\",function(){if(!want)return;var m=open(),p=m&&m.querySelector(\".info\");moving=true;" +
            "try{if(pop&&pop!==p)pop.hidePopover();if(p&&!p.matches(\":popover-open\"))p.showPopover();}catch(x){}moving=false;if(!m)want=false;});" +
            "function lit(info,p){var a=info.querySelectorAll(\"[data-pin]\");" +
            "for(var i=0;i<a.length;i++)a[i].classList.toggle(\"lit\",p!==null&&a[i].getAttribute(\"data-pin\")===p);}" +
            "document.addEventListener(\"mouseover\",function(e){var t=e.target;if(!t.closest)return;var info=t.closest(\".info\");if(!info)return;" +
            "var d=t.closest(\"[data-pin]\");lit(info,d?d.getAttribute(\"data-pin\"):null);});" +
            "document.addEventListener(\"click\",function(e){var c=e.target.closest&&e.target.closest(\"a[href='\"+closed+\"']\");" +
            "if(c){e.preventDefault();shut();return;}" +
            "var r=e.target.closest&&e.target.closest(\"tr[data-go]\");if(r&&!e.target.closest(\"a\")){location.href=r.getAttribute(\"data-go\");return;}" +
            "var b=e.target.closest&&e.target.closest(\"[data-copy]\");" +
            "if(!b||!navigator.clipboard)return;var w=b.textContent;navigator.clipboard.writeText(b.getAttribute(\"data-copy\"))" +
            ".then(function(){b.textContent=\"Copied\";setTimeout(function(){b.textContent=w;},1500);});});})();";

        public static readonly string ScriptHash =
            "sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionPages.Script)));

        // Nothing but the style, the script above and the replay's may run - which fetches a recording, from this site alone - pictures
        // only from this site (the captures and their pinout
        // drawings - nothing of the published data since the baseline went, server 16.0.0), and forms post only to this site
        // ("Report content", the administrator's delete and signing out). The script copies to the clipboard, which asks for
        // nothing more.
        public static string ContentSecurityPolicy() =>
            $"default-src 'none'; style-src '{CollectionPages.StyleHash}'; script-src '{CollectionPages.ScriptHash}' '{CollectionReplay.ScriptHash}'; " +
            "img-src 'self'; connect-src 'self'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'";
    }

    // ###########################################################################################
    // WHO READS THE PAGE. Anybody: the page. The administrator, signed in on the website: the way to delete it, with the token
    // the form carries (WebSessions.Csrf), and a collection offline for everybody else, said so.
    // ###########################################################################################
    public sealed record CollectionPageView
    {
        public static readonly CollectionPageView SignedOut = new();

        public CollectionViewer? Viewer { get; init; }

        public string? Csrf { get; init; }

        // The administrator asked to delete the collection (?remove=1) - the question shown, with its form.
        public bool RemovingCollection { get; init; }

        // Offline for everybody else - shown to the administrator alone (CollectionFlows.FindShownToAsync), saying so.
        public CollectionOffline Offline { get; init; }

        // Why the administrator's delete was refused (code review, 2026-11-27: the page came back with an error status and no
        // words).
        public IReadOnlyList<string> PageErrors { get; init; } = [];

        // Where a component's file can be opened - the server's own data trees (CollectionFileLinks) - or null where it cannot,
        // and it is left out. Null: no file is linked.
        public Func<CollectionFile, string?>? FileUrl { get; init; }
    }

    // The reader signed in - never the account's address or anything else of it.
    public sealed record CollectionViewer(long Id, string DisplayName, bool IsAdministrator);
}
