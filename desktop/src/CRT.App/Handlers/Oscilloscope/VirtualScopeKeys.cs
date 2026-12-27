using Avalonia.Input;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE KEYS THAT TURN AN OSCILLOSCOPE'S SCREEN, live or replayed - the component info window's own
    // (Controlling-oscilloscope-with-keyboard).
    // ###########################################################################################
    public static class VirtualScopeKeys
    {
        public static VirtualScopeControl? ControlOf(Key key) => key switch
        {
            Key.Up => VirtualScopeControl.TriggerLevelUp,
            Key.Down => VirtualScopeControl.TriggerLevelDown,
            Key.Add => VirtualScopeControl.TimeDivShorter,
            Key.Subtract => VirtualScopeControl.TimeDivLonger,
            Key.NumPad1 => VirtualScopeControl.VoltsDivOne,
            Key.NumPad2 => VirtualScopeControl.VoltsDivTwo,
            _ => null,
        };
    }
}
