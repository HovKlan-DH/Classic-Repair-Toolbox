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

            if (series.StartsWith(brand, StringComparison.OrdinalIgnoreCase) && CollectionCaptures.Blank(series[brand.Length..]) is { } rest)
                series = rest;

            return $"{brand} | {series}";
        }

        // ###########################################################################################
        // THE COMPONENT AS THE WINDOW SHOWS IT: its title ("U7 | VIC-II | 6569"), category line, short description, what it is
        // there for as plain text (a note with formatting read as its words - the page shows no formatting), and its pins as the
        // window lists them, of the region shown - each held to what the server takes (CollectionRules), cut rather than
        // refused. Null with nothing to tell.
        // ###########################################################################################
        public static CollectionComponent? ComponentOf(
            string label,
            string? title,
            string? categoryLine,
            string? description,
            string? purposeMarkup,
            IEnumerable<ComponentPopupPin> pins)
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

            var component = new CollectionComponent(
                label.Trim(),
                CollectionCaptures.Cut(title, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(categoryLine, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(description, CollectionRules.MaximumComponentTextLength),
                CollectionCaptures.Cut(purpose, CollectionRules.MaximumPurposeLength),
                listed.Count == 0 ? null : listed);

            return component is { Title: null, CategoryLine: null, Description: null, Purpose: null, Pins: null } ? null : component;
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
