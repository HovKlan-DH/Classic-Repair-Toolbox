namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE COLORS OF CRT'S OSCILLOSCOPE SCREEN - the live screen, a replay (VirtualScopeView) and the picture drawn of a
    // recording (RecordingStill). Dark in both themes, as an oscilloscope's own screen and the published baselines' pictures
    // are, so a baseline looks the same in a thumbnail, beside an old screenshot and replayed.
    // ###########################################################################################
    public static class ScopeScreenColors
    {
        public const uint Background = 0xFF0F1216;
        public const uint Grid = 0xFF262C34;
        public const uint Axis = 0xFF4A525C;
        public const uint Trigger = 0xFFFF8A3D;
        public const uint Channel1 = 0xFFF2C230;
    }
}
