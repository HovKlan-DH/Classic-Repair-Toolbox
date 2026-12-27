namespace CRT.Mobile.Views;

// ###########################################################################################
// THE IPAD'S WINDOW CONTROLS (found 2026-12-13 in the iPad simulator, before the first App Store
// review - Apple's reviewers try iPhone apps on an iPad; owner request: "fix the iPad overlap").
// iPadOS 26 and later show an iPhone app in a window, with its close, minimise and full-screen
// dots in the top-left corner, over the app's own top bar: they covered the back arrow, the first
// page's icon and the feedback sheet's Cancel (the feedback is a page under the same bar since
// 2026-12-14).
//
// UIKit says how far they reach in from the left edge, beyond the safe area every app keeps clear
// anyway (its safe area with corner adaptation). The iOS app sets Width to ask it
// (IosWindowControls), and MainView moves the bars' contents right by that much - and the pages
// without a bar, the first page its title card (HardwareListPage) and the sideways schematic what
// is over its picture (SchematicPage) - asked again
// whenever the window changes size, as the controls come and go with the iPad's window modes.
// Null everywhere else; 0 on an iPhone, which has no window controls.
// ###########################################################################################
public static class WindowControls
{
    public static Func<double>? Width { get; set; }
}
