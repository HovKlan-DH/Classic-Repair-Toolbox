namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE COLORS OF CRT'S OSCILLOSCOPE SCREEN - the live screen, a replay (VirtualScopeView) and the picture drawn of a
    // recording (RecordingStill). Dark in both themes, as an oscilloscope's own screen and the published baselines' pictures
    // are, so a baseline looks the same in a thumbnail, beside an old screenshot and replayed. The look "Bench", picked by the owner of
    // six shown (2026-12-03: "Bench + Soft lines + Glow"): a bench oscilloscope's black - its grid since 2026-12-04 solid lines, darker than
    // the dots were (owner request: "Can we try and have the grid as darker solid lines instead of the lighter dots?"). The replay on a
    // collection's page is in the same colors, written a second time (CollectionReplay.js).
    // ###########################################################################################
    public static class ScopeScreenColors
    {
        public const uint Background = 0xFF000000;

        // The grid's lines: discreet - 2 to 1 on the black - as there is one at every division; the frame and the two axes, which carry
        // the marks of the fifths, stand out from them.
        public const uint Grid = 0xFF3E464D;
        public const uint Axis = 0xFF8C959C;

        // How much of the trigger's color its level's dashed line has - a discreet line, under the trace (owner request, 2026-12-04: "a discrete
        // dashed line for the trigger level (same color as the marker and text for trigger level)") - all of it while pointed at. Its moment's
        // line down the grid the same (owner request, 2026-12-04: "Like there is the dashed line for the vertical trigger level, then have the
        // same for the horizontal trigger").
        public const double LevelLineShare = 0.5;

        // Its dashes and the gaps between them, in pixels at 100%.
        public const int LevelLineDash = 4;

        public const uint Trigger = 0xFFFF9A3C;
        public const uint Channel1 = 0xFFFFE14A;

        // The crosshair: a hairline of white in a dark casing, which is what is seen of it on the trace - the line alone is 1.3 to 1 there
        // (owner request, 2026-12-03, of the magenta it was: "is this really the prettiest we can do this?"), its tags filled in its color, its
        // box quiet.
        public const uint Cursor = 0xFFFFFFFF;
        public const uint CursorCasing = 0xB0000000;
        public const uint CursorText = 0xFFFFFFFF;
        public const uint CursorBox = 0xF014181C;
        public const uint CursorBoxEdge = 0xFF59636B;
        public const uint AxisText = 0xFFC3CAD0;

        // A part of the time selected with SHIFT and a drag (ScopeSelection; owner request, 2026-12-04): a band of so much of this color, edged
        // in all of it and its span written in the screen's black on it - the readings' frames in it too, while they measure it - and the time
        // outside it under so much of the screen's black, over the trace.
        public const uint Selection = 0xFF5AB4FF;
        public const double SelectionShare = 0.18;
        public const double SelectionShadeShare = 0.55;

        // The controls and the readings over and under the graph, and the half of a control that is pointed at.
        public const uint Control = 0xFF1C2126;
        public const uint ControlEdge = 0xFF3D464E;
        public const uint ControlPointed = 0xFF333B43;

        // The trace's line, at any size - over its halo (TraceGlow).
        public const double TraceWidth = 2;
    }
}
