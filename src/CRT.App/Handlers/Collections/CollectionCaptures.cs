using System;
using System.Collections.Generic;
using System.Linq;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace Handlers.Collections
{
    // ###########################################################################################
    // A CAPTURE AS A COLLECTION KEEPS IT (2026-11-26) - made in the component info window from the image shown as the capture was
    // taken: its pin, signal name and expected reading; the oscilloscope's settings READ BACK from it (BaselineSettingWords spells
    // them as a baseline does, "50us", "500mV"), a value it did not answer left out; and what the window showed of its component
    // then (ComponentOf - owner request, 2026-11-27: the page shows "something like the component info window" beside a capture
    // seen large). The board's baseline for the pin is no longer kept (owner decision, 2026-11-27: "not relevant").
    // ###########################################################################################
    public static class CollectionCaptures
    {
        public static LocalCapture CaptureOf(
            ComponentImageEntry shown,
            ScopeSettingsReading? reading,
            CollectionComponent? component,
            string? oscilloscope,
            DateTimeOffset now)
        {
            ArgumentNullException.ThrowIfNull(shown);

            // A baseline names its pin, its signal and what it should read; a picture of the component shown (its "Pinout", say)
            // is of no pin, and its name is no signal (2026-11-29: the owner's captures over "Pinout" read "U21 - Pinout") - the
            // pin is typed in the collection window then (WithPin).
            bool baseline = ComponentImageKinds.IsScopeBaseline(shown);

            return new LocalCapture
            {
                ComponentLabel = shown.BoardLabel.Trim(),
                Pin = CollectionCaptures.Blank(shown.Pin),
                SignalName = baseline ? CollectionCaptures.Blank(shown.Name) : null,
                ExpectedReading = baseline ? CollectionCaptures.Blank(shown.ExpectedOscilloscopeReading) : null,
                TimePerDivision = BaselineSettingWords.TimeDiv(reading?.TimeDivSeconds),
                VoltsPerDivision = BaselineSettingWords.VoltsDiv(reading?.VoltsDivVolts),
                TriggerLevel = BaselineSettingWords.TriggerLevel(reading?.TriggerLevelVolts),
                Component = component,
                Oscilloscope = CollectionCaptures.Cut(oscilloscope, CollectionRules.MaximumNameLength),
                CapturedUtc = now
            };
        }

        // ###########################################################################################
        // A deep capture's picture drawn by another view of its recording ("Set view as thumbnail"; "" as captured): its settings are that
        // view's, as a baseline's are - what is seen is what they say.
        // ###########################################################################################
        public static LocalCapture WithView(LocalCapture capture, string? view, ScopeSettingsReading settings)
        {
            ArgumentNullException.ThrowIfNull(capture);
            ArgumentNullException.ThrowIfNull(settings);

            return capture with
            {
                RecordingView = CollectionCaptures.Blank(view),
                TimePerDivision = BaselineSettingWords.TimeDiv(settings.TimeDivSeconds),
                VoltsPerDivision = BaselineSettingWords.VoltsDiv(settings.VoltsDivVolts),
                TriggerLevel = BaselineSettingWords.TriggerLevel(settings.TriggerLevelVolts)
            };
        }

        // ###########################################################################################
        // THE OSCILLOSCOPE A CAPTURE IS TAKEN WITH (owner requests, 2026-11-28: "the oscilloscope brand and model should be shown";
        // 2026-11-29: "Oscilloscope: <b>Rigol</b> | <b>DS2202A</b>"): its vendor and model as the "Oscilloscope" tab lists them,
        // a "|" between them - "Rigol" and "DS2202A", "Rigol | DS2202A" - which the page shows each part bold, as a component's
        // title; a model whose name starts with its vendor's has it said once. Null with neither. (One taken before 2026-11-29
        // kept "Rigol DS1054Z".)
        // ###########################################################################################
        public static string? OscilloscopeNameOf(string? vendor, string? model)
        {
            string? brand = CollectionCaptures.Blank(vendor);
            string? series = CollectionCaptures.Blank(model);

            if (brand is null || series is null)
                return series ?? brand;

            // A model named as its vendor is the vendor said once (code review, 2026-11-29: "Rigol | Rigol").
            if (string.Equals(series, brand, StringComparison.OrdinalIgnoreCase))
                return brand;

            // Only as a word of its own - "PicoScope 2204A" by "Pico" is that model's whole name (code review, 2026-11-29: it came out
            // "Scope 2204A") - and with what parts it from the model: "Rigol-DS2202A" is "DS2202A", never "-DS2202A".
            if (series.StartsWith(brand, StringComparison.OrdinalIgnoreCase) && !char.IsLetterOrDigit(series[brand.Length]) &&
                CollectionCaptures.Blank(series[brand.Length..].TrimStart(' ', '-', '_', '.', '/', ':', '|')) is { } rest)
            {
                series = rest;
            }

            return $"{brand} | {series}";
        }

        // ###########################################################################################
        // THE COMPONENT AS THE WINDOW SHOWS IT: its title ("U7 | VIC-II | 6569"), category line, short description, what it is
        // there for as plain text (a note with formatting read as its words - the page shows no formatting), and its pins as the
        // window lists them, of the region shown - each held to what the server takes (CollectionRules), cut rather than
        // refused. Null with nothing to tell.
        //
        // *** AND THE REST OF THE WINDOW (owner request, 2026-11-29: "it works alike the application, where I both dynamically can
        // choose a pin from the table or the IC view. Also do show the other information in component info window, like files and
        // links"; server 18.3.0): where each pin is on its drawn pinout (`pinoutAreas`, PinAreasOf), its replacement parts, its
        // files - each by the checksum its bytes are stored under (ShaOfStoredFile), one with none left out, as the page could
        // not open it - and its links, a web address each. Held to the server's limits as the rest is.
        // ###########################################################################################
        public static CollectionComponent? ComponentOf(
            string label,
            string? title,
            string? categoryLine,
            string? description,
            string? purposeMarkup,
            IEnumerable<ComponentPopupPin> pins,
            IReadOnlyList<CollectionPinArea>? pinoutAreas = null,
            IEnumerable<ComponentPopupReplacement>? replacements = null,
            IEnumerable<(string Name, string FileName, string? StoredAt)>? files = null,
            IEnumerable<ComponentLinkEntry>? links = null)
        {
            ArgumentNullException.ThrowIfNull(pins);

            List<CollectionPin> listed = pins
                .Where(pin => !string.IsNullOrWhiteSpace(pin.Pin))
                .Take(CollectionRules.MaximumPinsPerComponent)
                .Select(pin => new CollectionPin(
                    CollectionCaptures.Cut(pin.Pin, CollectionRules.MaximumSettingLength)!,
                    CollectionCaptures.Cut(pin.Name, CollectionRules.MaximumNameLength),
                    CollectionCaptures.Cut(pin.Direction, CollectionRules.MaximumSettingLength),
                    CollectionCaptures.Cut(pin.Net, CollectionRules.MaximumNameLength),
                    CollectionCaptures.Cut(pin.Reading, CollectionRules.MaximumReadingLength)))
                .ToList();

            string? purpose = string.IsNullOrWhiteSpace(purposeMarkup) ? null : RichNote.PlainOf(RichNote.TrimMarkup(purposeMarkup));

            List<CollectionReplacement> replacing = (replacements ?? [])
                .Select(row => new CollectionReplacement(
                    CollectionCaptures.Cut(row.Title, CollectionRules.MaximumComponentTextLength) ?? string.Empty,
                    CollectionCaptures.Cut(row.Note, CollectionRules.MaximumCaptionLength)))
                .Where(row => row.Title.Length > 0 || row.Note is not null)
                .Take(CollectionRules.MaximumComponentListLength)
                .ToList();

            List<CollectionFile> stored = (files ?? [])
                .Where(file => !string.IsNullOrWhiteSpace(file.Name) && (file.FileName?.Length ?? 0) <= CollectionRules.MaximumLinkLength)
                .Select(file => (file, Sha: CollectionCaptures.ShaOfStoredFile(file.StoredAt)))
                .Where(file => file.Sha is not null)
                .Select(file => new CollectionFile(
                    CollectionCaptures.Cut(file.file.Name, CollectionRules.MaximumComponentTextLength)!,
                    file.file.FileName?.Trim() ?? string.Empty,
                    file.Sha!))
                .Take(CollectionRules.MaximumComponentListLength)
                .ToList();

            // Each link as CRT opens it (LinkTarget - "www.lemon64.com/..." gets its https://; code review, 2026-11-29: typed
            // without one it was left off the page while the window opened it), then only a web address.
            List<CollectionLink> linked = (links ?? [])
                .Select(link => (link.Name, Url: LinkTarget.For(link.Url)))
                .Where(link => CollectionRules.IsForumLink(link.Url))
                .Select(link => new CollectionLink(CollectionCaptures.Cut(link.Name, CollectionRules.MaximumComponentTextLength) ?? string.Empty, link.Url!))
                .Take(CollectionRules.MaximumComponentListLength)
                .ToList();

            var component = new CollectionComponent(
                label.Trim(),
                CollectionCaptures.Cut(title, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(categoryLine, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(description, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(purpose, CollectionRules.MaximumPurposeLength),
                listed.Count == 0 ? null : listed,
                pinoutAreas is { Count: > 0 } ? pinoutAreas.Take(CollectionRules.MaximumPinsPerComponent).ToList() : null,
                replacing.Count == 0 ? null : replacing,
                stored.Count == 0 ? null : stored,
                linked.Count == 0 ? null : linked);

            return component is { Title: null, CategoryLine: null, Description: null, Purpose: null, Pins: null, Replacements: null, Files: null, Links: null }
                ? null
                : component;
        }

        // ###########################################################################################
        // The checksum a file's bytes are stored under, read off where it was found: "<data>/Files/3f/3f7a...e1.pdf" is
        // "3f7a...e1" (DataTreeLayout.StoredFilePath - a draft's store keeps them so too). Null for a file under a name of its own
        // (one just picked in a draft), which no tree on the server holds.
        // ###########################################################################################
        public static string? ShaOfStoredFile(string? path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return null;

            string name = System.IO.Path.GetFileNameWithoutExtension(path.Trim());

            return DataTreeLayout.IsSha256(name) ? name : null;
        }

        // ###########################################################################################
        // WHERE EACH PIN IS ON THE DRAWN PINOUT, as parts of the drawing's width and height - the drawing pictured at any size
        // keeps them (ComponentInfoWindow.PinoutPictureForCollection): each pin's area as the drawing takes a pointer on it (the
        // case's PinoutGeometry.AreaOf, a part's lead), cut to the drawing, rounded to a ten-thousandth. Each pin once; an area
        // outside the drawing, or of no size AS ROUNDED, left out (code review, 2026-11-29: a sliver at the drawing's edge, kept
        // before rounding, went with a width of 0, and the server refused the whole share for it).
        // ###########################################################################################
        public static IReadOnlyList<CollectionPinArea> PinAreasOf(IEnumerable<(int Pin, double X, double Y, double Width, double Height)> areas, double width, double height)
        {
            ArgumentNullException.ThrowIfNull(areas);

            if (!(width > 0) || !(height > 0))
                return [];

            static double Part(double value) => Math.Round(Math.Clamp(value, 0, 1), 4);

            var found = new List<CollectionPinArea>();
            var seen = new HashSet<int>();

            foreach ((int pin, double x, double y, double w, double h) in areas)
            {
                double left = Math.Max(0, x), top = Math.Max(0, y), right = Math.Min(width, x + w), bottom = Math.Min(height, y + h);

                if (pin < 1 || pin > CollectionRules.MaximumPinNumber || right - left <= 0 || bottom - top <= 0 || seen.Contains(pin))
                    continue;

                var area = new CollectionPinArea(pin, Part(left / width), Part(top / height), Part((right - left) / width), Part((bottom - top) / height));

                if (area.Width <= 0 || area.Height <= 0)
                    continue;

                seen.Add(pin);
                found.Add(area);
            }

            return found.Take(CollectionRules.MaximumPinsPerComponent).ToList();
        }

        // ###########################################################################################
        // *** THE PIN, TYPED IN THE COLLECTION WINDOW (owner request, 2026-11-29: "do capture the pin number, and make that pin
        // number editable in the collection (in CRT app) afterwards"). *** A capture taken over a picture of the component has no
        // pin, and one taken over the wrong baseline the wrong one. Changed, its signal name and expected reading - the old pin's -
        // follow the new pin: what the component's pin list said of it as it was captured (`Component.Pins`), else none. The same
        // pin, in other capitals or with spaces round it, is no change. At most what the server takes (CollectionRules).
        // ###########################################################################################
        public static LocalCapture WithPin(LocalCapture capture, string? typed)
        {
            ArgumentNullException.ThrowIfNull(capture);

            string? pin = CollectionCaptures.Cut(typed, CollectionRules.MaximumNameLength);

            if (string.Equals(pin, capture.Pin?.Trim(), StringComparison.OrdinalIgnoreCase))
                return capture;

            CollectionPin? listed = pin is null
                ? null
                : capture.Component?.Pins?.FirstOrDefault(known => string.Equals(known.Pin.Trim(), pin, StringComparison.OrdinalIgnoreCase));

            // A reading of several lines is the pin's baselines disagreeing - no one reading of this capture.
            string? reading = listed?.Reading is { } said && !said.Contains('\n', StringComparison.Ordinal) ? said : null;

            return capture with
            {
                Pin = pin,
                SignalName = CollectionCaptures.Cut(listed?.Name, CollectionRules.MaximumNameLength),
                ExpectedReading = CollectionCaptures.Cut(reading, CollectionRules.MaximumNameLength)
            };
        }

        // A capture's own headline as typed: one line, trimmed, at most what the server takes - none for nothing.
        public static string? HeadlineOf(string? typed) =>
            CollectionCaptures.Cut(
                typed?.Replace("\r\n", " ", StringComparison.Ordinal).Replace('\r', ' ').Replace('\n', ' '),
                CollectionRules.MaximumHeadlineLength);

        private static string? Blank(string? text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();

        // Trimmed and at most `length` characters, never half of one written as two; null for nothing.
        private static string? Cut(string? text, int length)
        {
            if (CollectionCaptures.Blank(text) is not { } trimmed)
                return null;

            if (trimmed.Length <= length)
                return trimmed;

            int cut = char.IsHighSurrogate(trimmed[length - 1]) ? length - 1 : length;

            return trimmed[..cut].TrimEnd();
        }
    }
}
