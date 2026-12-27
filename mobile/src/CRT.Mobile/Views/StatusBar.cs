namespace CRT.Mobile.Views;

// ###########################################################################################
// EVERY PAGE BELOW THE STATUS BAR (found 2026-12-16 in the 13" iPad Pro simulator): turned sideways,
// UIKit gave a safe area at the top lower than its own status bar, and the board's line over every
// page's title was drawn under the status bar's date. The iOS app sets KeepBelow (IosStatusBar),
// which makes the safe area reach the status bar's bottom; MainView asks it whenever the safe area or
// the window's size changes. Null everywhere else.
// ###########################################################################################
public static class StatusBar
{
    public static Action? KeepBelow { get; set; }
}
