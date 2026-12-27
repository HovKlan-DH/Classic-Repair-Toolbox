using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Handlers.Oscilloscope
{
    public sealed class ScopeMappedValue
    {
        public string RawValue { get; init; } = string.Empty;
        public string MatchedDisplayValue { get; init; } = string.Empty;
        public double NumericValue { get; init; }
        public string ScpiValue { get; init; } = string.Empty;

        // The scope has no such step, and this is the one nearest to it (TryMapTimeDiv).
        public bool IsNearest { get; init; }
    }

    public static class ScopeValueMapper
    {
        private delegate bool ValueParser(string text, out double value);

        // ###########################################################################################
        // Maps a board Excel T/DIV value to a supported oscilloscope T/DIV value and SCPI number - THE NEAREST ONE WHERE THE SCOPE HAS NO
        // SUCH STEP: a baseline's T/DIV is a step of the oscilloscope it was measured with, and another's may be others - Siglent's
        // SDS1000CML+, CNL+ and DL+ step 1-2.5-5, so every baseline at 2, 20 or 200 was left out of the synchronizing (code review,
        // 2026-12-23; until then the nearest only for a baseline whose picture is a view of its recording, since 2026-12-02).
        // ###########################################################################################
        public static bool TryMapTimeDiv(
            ComponentImageEntry componentImageEntry,
            OscilloscopeEntry oscilloscopeEntry,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (string.IsNullOrWhiteSpace(componentImageEntry.TimeDiv))
            {
                return false;
            }

            if (!TryParseTimeValue(componentImageEntry.TimeDiv, out double seconds))
            {
                return false;
            }

            return TryMatchSupportedValue(
                       componentImageEntry.TimeDiv,
                       seconds,
                       oscilloscopeEntry.TimeDivList,
                       TryParseTimeValue,
                       out mappedValue) ||
                   TryMatchNearestTimeDiv(componentImageEntry.TimeDiv, seconds, oscilloscopeEntry.TimeDivList, out mappedValue);
        }

        // The T/DIV of the list the fewest times longer or shorter.
        private static bool TryMatchNearestTimeDiv(string rawValue, double seconds, string supportedValuesCsv, out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();
            List<(string DisplayValue, double NumericValue)> supported =
                ParseSupportedValues(supportedValuesCsv, TryParseTimeValue).Where(value => value.NumericValue > 0).ToList();

            if (supported.Count == 0 || seconds <= 0)
            {
                return false;
            }

            (string display, double nearest) = supported.MinBy(value => Math.Abs(Math.Log(value.NumericValue / seconds)));
            mappedValue = new ScopeMappedValue
            {
                RawValue = rawValue.Trim(),
                MatchedDisplayValue = display,
                NumericValue = nearest,
                ScpiValue = FormatScpiNumber(nearest),
                IsNearest = true
            };
            return true;
        }

        // ###########################################################################################
        // Maps a board Excel V/DIV value to a supported oscilloscope V/DIV value and SCPI number.
        // ###########################################################################################
        public static bool TryMapVoltsDiv(
            ComponentImageEntry componentImageEntry,
            OscilloscopeEntry oscilloscopeEntry,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (string.IsNullOrWhiteSpace(componentImageEntry.VoltsDiv))
            {
                return false;
            }

            if (!TryParseVoltageValue(componentImageEntry.VoltsDiv, out double volts))
            {
                return false;
            }

            if (!TryMatchSupportedValue(
                componentImageEntry.VoltsDiv,
                volts,
                oscilloscopeEntry.VoltsDivList,
                TryParseVoltageValue,
                out mappedValue))
            {
                return false;
            }

            return true;
        }

        // ###########################################################################################
        // Maps a board Excel trigger level value to a SCPI numeric voltage value.
        // ###########################################################################################
        public static bool TryMapTriggerLevel(
            ComponentImageEntry componentImageEntry,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (string.IsNullOrWhiteSpace(componentImageEntry.TriggerLevelVolts))
            {
                return false;
            }

            if (!TryParseVoltageValue(componentImageEntry.TriggerLevelVolts, out double volts))
            {
                return false;
            }

            mappedValue = new ScopeMappedValue
            {
                RawValue = componentImageEntry.TriggerLevelVolts,
                MatchedDisplayValue = componentImageEntry.TriggerLevelVolts.Trim(),
                NumericValue = volts,
                ScpiValue = FormatScpiNumber(volts)
            };

            return true;
        }

        // ###########################################################################################
        // Parses a time text such as 5ms, 100us, 5ns or 1s into seconds.
        // ###########################################################################################
        public static bool TryParseTimeValue(string text, out double seconds)
        {
            seconds = 0;

            if (!TrySplitEngineeringValue(text, out double value, out string unit))
            {
                return false;
            }

            switch (NormalizeUnit(unit))
            {
                case "s":
                    seconds = value;
                    return true;

                case "ms":
                    seconds = value / 1000.0;
                    return true;

                case "us":
                    seconds = value / 1000000.0;
                    return true;

                case "ns":
                    seconds = value / 1000000000.0;
                    return true;

                default:
                    return false;
            }
        }

        // ###########################################################################################
        // Parses a voltage text such as 1V, 500mV, 0.5V or 2mV into volts.
        // ###########################################################################################
        public static bool TryParseVoltageValue(string text, out double volts)
        {
            volts = 0;

            if (!TrySplitEngineeringValue(text, out double value, out string unit))
            {
                return false;
            }

            switch (NormalizeUnit(unit))
            {
                case "v":
                    volts = value;
                    return true;

                case "mv":
                    volts = value / 1000.0;
                    return true;

                case "uv":
                    volts = value / 1000000.0;
                    return true;

                default:
                    return false;
            }
        }

        // ###########################################################################################
        // Matches a parsed board value against the supported values list from the main Excel file.
        // ###########################################################################################
        private static bool TryMatchSupportedValue(
            string rawValue,
            double numericValue,
            string supportedValuesCsv,
            ValueParser parser,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (string.IsNullOrWhiteSpace(supportedValuesCsv))
            {
                return false;
            }

            var supportedValues = supportedValuesCsv
                .Split(',')
                .Select(value => value.Trim())
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .ToList();

            foreach (string supportedValue in supportedValues)
            {
                if (!parser(supportedValue, out double supportedNumericValue))
                {
                    continue;
                }

                if (AreEquivalent(numericValue, supportedNumericValue))
                {
                    mappedValue = new ScopeMappedValue
                    {
                        RawValue = rawValue.Trim(),
                        MatchedDisplayValue = supportedValue,
                        NumericValue = supportedNumericValue,
                        ScpiValue = FormatScpiNumber(supportedNumericValue)
                    };
                    return true;
                }
            }

            return false;
        }

        // ###########################################################################################
        // Splits an engineering value into its numeric and unit parts using invariant parsing.
        // ###########################################################################################
        private static bool TrySplitEngineeringValue(string text, out double value, out string unit)
        {
            value = 0;
            unit = string.Empty;

            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            string trimmed = text.Trim();
            int unitStart = 0;

            while (unitStart < trimmed.Length &&
                   (char.IsDigit(trimmed[unitStart]) ||
                    trimmed[unitStart] == '.' ||
                    trimmed[unitStart] == '-' ||
                    trimmed[unitStart] == '+'))
            {
                unitStart++;
            }

            if (unitStart == 0 || unitStart >= trimmed.Length)
            {
                return false;
            }

            string numericPart = trimmed.Substring(0, unitStart).Trim();
            unit = trimmed.Substring(unitStart).Trim();

            return double.TryParse(
                numericPart,
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out value);
        }

        // ###########################################################################################
        // Normalizes engineering unit text so Excel variations like uS, us and µs compare equally.
        // ###########################################################################################
        private static string NormalizeUnit(string unit)
        {
            return unit
                .Trim()
                .Replace("µ", "u", StringComparison.Ordinal)
                .ToLowerInvariant();
        }

        // ###########################################################################################
        // Compares two numeric values with a small tolerance for engineering notation matching.
        // ###########################################################################################
        private static bool AreEquivalent(double left, double right)
        {
            double delta = Math.Abs(left - right);
            // Purely relative. T/DIV values are in seconds, so a nanosecond timebase IS ~1e-9;
            // flooring the scale at 1.0 made this an ABSOLUTE 1e-9 tolerance and turned every
            // adjacent nanosecond value (1ns vs 2ns) into a false match.
            double scale = Math.Max(Math.Abs(left), Math.Abs(right));
            return delta <= scale * 1e-9;
        }

        // ###########################################################################################
        // Formats a numeric SCPI value using invariant culture and lower-case exponent notation.
        // ###########################################################################################
        private static string FormatScpiNumber(double value)
        {
            return value.ToString("G15", CultureInfo.InvariantCulture)
                .Replace("E", "e", StringComparison.Ordinal);
        }

        // ###########################################################################################
        // Resolves the previous or next supported T/DIV value from the oscilloscope definition list
        // while preserving the exact order defined in the main Excel data file.
        // ###########################################################################################
        public static bool TryGetAdjacentTimeDivValue(
            OscilloscopeEntry oscilloscopeEntry,
            double currentSeconds,
            int offset,
            out ScopeMappedValue mappedValue) =>
            TryGetAdjacentValue(oscilloscopeEntry.TimeDivList, TryParseTimeValue, currentSeconds, offset, out mappedValue);

        // ###########################################################################################
        // The T/DIV and V/DIV values of a model's lists, none for no model - stepped through by ScopeSteps.
        // ###########################################################################################
        public static IReadOnlyList<double> TimeDivsOf(OscilloscopeEntry? oscilloscopeEntry) =>
            ValuesOf(oscilloscopeEntry?.TimeDivList, TryParseTimeValue);

        public static IReadOnlyList<double> VoltsDivsOf(OscilloscopeEntry? oscilloscopeEntry) =>
            ValuesOf(oscilloscopeEntry?.VoltsDivList, TryParseVoltageValue);

        private static List<double> ValuesOf(string? supportedValuesCsv, ValueParser parser) =>
            ParseSupportedValues(supportedValuesCsv ?? string.Empty, parser).Select(value => value.NumericValue).ToList();

        private static bool TryGetAdjacentValue(
            string supportedValuesCsv,
            ValueParser parser,
            double currentValue,
            int offset,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (offset == 0 || string.IsNullOrWhiteSpace(supportedValuesCsv))
            {
                return false;
            }

            var supportedValues = ParseSupportedValues(supportedValuesCsv, parser);

            if (supportedValues.Count == 0)
            {
                return false;
            }

            int currentIndex = supportedValues.FindIndex(value =>
                AreEquivalent(currentValue, value.NumericValue));

            if (currentIndex < 0)
            {
                return false;
            }

            int targetIndex = currentIndex + offset;
            if (targetIndex < 0 || targetIndex >= supportedValues.Count)
            {
                return false;
            }

            var targetValue = supportedValues[targetIndex];

            mappedValue = new ScopeMappedValue
            {
                RawValue = targetValue.DisplayValue,
                MatchedDisplayValue = targetValue.DisplayValue,
                NumericValue = targetValue.NumericValue,
                ScpiValue = FormatScpiNumber(targetValue.NumericValue)
            };

            return true;
        }

        // ###########################################################################################
        // Parses the supported engineering values CSV into ordered display/numeric pairs, skipping
        // any malformed entries while preserving the original Excel-defined order.
        // ###########################################################################################
        private static List<(string DisplayValue, double NumericValue)> ParseSupportedValues(
            string supportedValuesCsv,
            ValueParser parser)
        {
            return supportedValuesCsv
                .Split(',')
                .Select(value => value.Trim())
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Select(value => new
                {
                    DisplayValue = value,
                    Success = parser(value, out double numericValue),
                    NumericValue = numericValue
                })
                .Where(value => value.Success)
                .Select(value => (value.DisplayValue, value.NumericValue))
                .ToList();
        }

        // ###########################################################################################
        // Resolves a fixed V/DIV value against the supported oscilloscope V/DIV list and returns the
        // matching display text and SCPI numeric value.
        // ###########################################################################################
        public static bool TryGetSupportedVoltsDivValue(
            OscilloscopeEntry oscilloscopeEntry,
            double volts,
            out ScopeMappedValue mappedValue)
        {
            mappedValue = new ScopeMappedValue();

            if (string.IsNullOrWhiteSpace(oscilloscopeEntry.VoltsDivList))
            {
                return false;
            }

            string rawValue = $"{volts.ToString("0.###", CultureInfo.InvariantCulture)}V";

            return TryMatchSupportedValue(
                rawValue,
                volts,
                oscilloscopeEntry.VoltsDivList,
                TryParseVoltageValue,
                out mappedValue);
        }


    }
}