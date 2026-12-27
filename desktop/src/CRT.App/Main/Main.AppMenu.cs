using System.Linq;
using Avalonia.Controls;

namespace CRT
{
    // ###########################################################################################
    // "ABOUT CLASSIC REPAIR TOOLBOX" IN macOS'S APP MENU (code review, 2026-12-10): with no menu of CRT's own there, Avalonia put
    // "About Avalonia" first in it, opening Avalonia's own dialog under CRT's name (AvaloniaNativeMenuExporter.CreateDefaultAppMenu).
    // CRT's item (App.axaml, App.OnAboutMenuItemClick) shows CRT's "About" tab, the window brought to the front - what a click on
    // the tab does, so never where that click would not land: a dialog open over the window, a wait under its BusyOverlay, or an
    // introduction tour. The menu is outside the window and none of those covers it. Only macOS shows an Application's menu.
    // NOR BEFORE THE WINDOW IS SHOWN (code review, 2026-12-10): App makes it the application's main window before the splash has
    // waited for its first board, and an Activate then could bring a window not drawn yet forward beside the splash, which would
    // then open on "About" rather than "Schematics".
    // ###########################################################################################
    public partial class Main
    {
        // True when the "About" tab was shown.
        internal bool ShowAboutFromAppMenu()
        {
            if (!this.IsVisible || this.OwnedWindows.Any(owned => owned.IsDialog) || BusyOverlay.For(this)?.IsBusy == true || this.TourOverlay.IsShowing)
            {
                return false;
            }

            this.MainTabControl.SelectedItem = this.AboutTabItem;
            this.Activate();
            return true;
        }
    }
}
