using System;
using Avalonia.Controls;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// *** EVERY WINDOW WITH A WAIT HAS AN OVERLAY TO SHOW IT ON (owner decision, 2026-09-28: "I want
// this method everywhere in the entire project where there is a Wait"). ***
//
// BusyOverlay.RunAsync on a window with no overlay still runs the work under the two-minute limit -
// it cannot hang - but it shows NOTHING, which is exactly the "Working..." problem this replaced. A
// host dropping its overlay would compile and pass every other test, so each one is named here.
//
// Every host is BUILT and asked through BusyOverlay.For, the way the code finds it. These used to
// read Main's and the file tree window's markup for "<ui:BusyOverlay" (code review, 2026-09-30):
// that passed with the element commented out, and tied the check to one prefix, so the "no overlay
// of its own" test would have passed vacuously once the prefix changed. The Maintainer tab (the
// separate CRT Maintainer application until 2026-09-29) has NO overlay of its own - its waits run
// under Main's - and a test says so, since a second one would dim only the tab.
//
// Main is built, never shown, with UserSettings and the workbook folder pointed at temp files -
// MainMaintainerTabTests' own setup.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class BusyOverlayHostsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public BusyOverlayHostsTests()
    {
        this.RedirectToTemp();
    }

    public void Dispose()
    {
        this.RedirectToTemp();
        this.thisWorkspace.Dispose();
    }

    private void RedirectToTemp()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbook-" + Guid.NewGuid().ToString("N")));
        // An EMPTY file, not a missing one: LoadFrom keeps the settings already in memory when the
        // file does not exist.
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
    }

    [Fact]
    public void Every_dialog_that_waits_on_something_has_an_overlay()
    {
        UiTest.Run(() =>
        {
            Assert.NotNull(BusyOverlay.For(new MySubmissionsWindow()));

            // ("KiCad data" was a window with an overlay of its own until 2026-10-30. It is a panel of
            // the Contribute tab now, whose waits run under Main's - KiCadDataPanelTests' host.)

            // (The component editor's window was here until 2026-10-26: CRT 4.0's component pane,
            // on the Contribute tab, waits under Main's overlay - TabDrafts' BusyOverlay.RunLocalAsync.)

            // Bringing a draft up to date reads two workbooks and may copy pictures (2026-10-13).
            Assert.NotNull(BusyOverlay.For(new DraftDriftWindow()));

            // "Add device" and "Edit device" copy a device's photos in (code review, 2026-11-08: on the UI thread, six
            // camera photos froze CRT's window with nothing said).
            Assert.NotNull(BusyOverlay.For(new OwnedDeviceWindow()));

            // "Capture from oscilloscope pin-by-pin" waits for the oscilloscope's screen and saves the draft at every Enter
            // (2026-11-20), in a window of its own over CRT's.
            Assert.NotNull(BusyOverlay.For(new BaselineCaptureWindow()));

            // Its virtual oscilloscope takes every capture since 2026-12-05 - setting the oscilloscope, its screen read and a capture put
            // into the draft wait there, where the contributor is looking.
            Assert.NotNull(BusyOverlay.For(new BaselineRunWindow()));

            // An oscilloscope collection's window tells the server of a comment and takes the page down (code review,
            // 2026-11-27: "Answer" clicked twice posted the answer twice).
            Assert.NotNull(BusyOverlay.For(new CollectionWindow()));

            // (The Maintainer tab's "Your account" window was here from 2026-10-03, with an overlay
            // of its own. Since 2026-10-04 it is "My account", a panel of the tab, whose waits run
            // under Main's like the rest of the tab - MyAccount_waits_under_the_tabs_window_overlay.)
        });
    }

    // ###########################################################################################
    // "My account" is a panel of the Maintainer tab since 2026-10-04, not a dialog: a change of name,
    // address or password waits under the overlay of the window the tab is in - CRT's own - so the
    // whole window is held while it runs, not a dialog over it.
    // ###########################################################################################
    [Fact]
    public void MyAccount_waits_under_the_tabs_window_overlay()
    {
        UiTest.Run(() =>
        {
            var tab = new TabMaintainer();
            BusyOverlay overlay = ClassicRepairToolbox.Tests.Ui.Maintainer.MaintainerTabHost.AddOverlay(tab);

            Assert.Same(overlay, BusyOverlay.For(tab.FindControl<MyAccountView>("MyAccountPanel")));
        });
    }

    // ###########################################################################################
    // Main's overlay must be a direct child of the window's ROOT grid: it fades its siblings when
    // it dims, so one nested deeper would fade only part of the window. (The Maintainer tab's file
    // tree window was checked here too until 2026-09-30, when the tree became the submission's
    // Files view - its waits, opening a file, now run under this one.)
    // ###########################################################################################
    [Fact]
    public void The_main_window_carries_the_overlay_over_its_whole_content()
    {
        UiTest.Run(() =>
        {
            var window = new CRT.Main();
            BusyOverlay? overlay = BusyOverlay.For(window);

            Assert.NotNull(overlay);
            Assert.Same(window.Content, overlay.Parent);
        });
    }

    // ###########################################################################################
    // *** THE MAINTAINER TAB HAS NO OVERLAY OF ITS OWN (2026-09-29). *** Its waits run under CRT's
    // window's one, found up the tree. A second one inside the tab would dim only the tab and block
    // nothing above it - the update banner, the other tabs' headers, the data-sync icon would all
    // stay clickable during a publish. It had one while it was a window, so this is the place a
    // careless copy would put it back.
    //
    // A tab built on its own has no window above it, so For finds only what is inside the tab.
    // ###########################################################################################
    [Fact]
    public void The_maintainer_tab_has_no_overlay_of_its_own()
    {
        UiTest.Run(() =>
        {
            Assert.Null(BusyOverlay.For(new TabMaintainer()));
        });
    }
}
