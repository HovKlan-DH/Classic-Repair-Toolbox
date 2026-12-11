using System;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // A LIVE SCREEN CUT OFF AT AN END OF THE OSCILLOSCOPE'S CONVERTER, AND THE VOLTS A DIVISION THAT HOLD IT (owner report, 2026-12-11, of
    // the 12 V supply pin of a C64 250425's U18, captured in a round going by the probe alone at 1 V a division with 0 V three divisions
    // down: "it shows as a pure flat line, and that seems not right - surely there must be some noise there?"). A point is one byte: 255
    // is everything at or over what the converter measures - 8.12 V there - and 0 everything at or under it. So the pin's 1.4 million
    // points were all 255, and no view of them shows the pin: what was past the converter was never measured.
    //
    // So a round reads the screen of the touch for it, and raises the oscilloscope's volts a division for that pin before it is captured
    // (BaselineCaptureWindow.WidenThenCaptureAsync), put back once the pin is done with:
    //
    //   - cut off at its top: the model's next step up, 0 V staying where it stands on the screen, in divisions - three down at 1 V is
    //     three down at 2 V, and 12 V is on it;
    //   - cut off at its foot with 0 V under the middle: the same volts, 0 V in the middle - what goes under 0 V then has half the screen;
    //   - cut off at both, or at its foot with 0 V in the middle already: the next step up, 0 V in the middle (a 9 V AC line, 12.7 V
    //     either way).
    //
    // Read again at the new volts, and widened again while it is still cut off - MostSteps times a pin at most.
    // ###########################################################################################
    public static class ScreenClipping
    {
        // The converter's ends.
        public const byte TopCode = byte.MaxValue;

        public const byte BottomCode = byte.MinValue;

        // This share of a screen's points at an end, and it is cut off there: a spike or two past the converter is no reason to show
        // the whole pin with fewer steps (AutomaticView.MostOffScreen lets as many off the screen).
        public const double Share = 0.01;

        // How many times a pin's volts are raised: 1 V to 2, 5, 10 and 20 V a division.
        public const int MostSteps = 4;

        // Which ends `codes` is cut off at.
        public static ClippedEnds Of(ReadOnlySpan<byte> codes)
        {
            if (codes.Length == 0)
            {
                return default;
            }

            int top = 0;
            int bottom = 0;

            foreach (byte code in codes)
            {
                top += code == TopCode ? 1 : 0;
                bottom += code == BottomCode ? 1 : 0;
            }

            double least = codes.Length * Share;
            return new ClippedEnds(top >= least, bottom >= least);
        }

        // ###########################################################################################
        // The volts a division and where 0 V stands - in volts from the middle of the screen, under it less than 0 - that hold more of a
        // screen cut off at `clipped`, from those it was read at. Null with nothing cut off, no scale, or no step further up.
        // ###########################################################################################
        public static ScreenVolts? Wider(ClippedEnds clipped, double voltsPerDivision, double zeroVolts, OscilloscopeEntry? model)
        {
            if (!clipped.Any || !(voltsPerDivision > 0) || !double.IsFinite(zeroVolts))
            {
                return null;
            }

            bool zeroIsUnder = zeroVolts < -1e-9 * voltsPerDivision;

            if (clipped.Bottom && !clipped.Top && zeroIsUnder)
            {
                return new ScreenVolts(voltsPerDivision, 0);
            }

            if (ScopeSteps.NextVoltsDiv(model, voltsPerDivision, more: true) is not double next)
            {
                return null;
            }

            return new ScreenVolts(next, clipped.Bottom ? 0 : zeroVolts / voltsPerDivision * next);
        }
    }

    // The ends of the converter a screen is cut off at.
    public readonly record struct ClippedEnds(bool Top, bool Bottom)
    {
        public bool Any => this.Top || this.Bottom;

        // "its top", "its foot", "both its ends" - for the log.
        public string Where => this.Top && this.Bottom ? "both its ends" : this.Top ? "its top" : "its foot";
    }

    // An oscilloscope's volts a division, and where its 0 V stands, in volts from the middle of the screen.
    public readonly record struct ScreenVolts(double VoltsPerDivision, double ZeroVolts);
}
