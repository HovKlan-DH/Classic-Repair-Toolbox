using Avalonia.Controls;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "About Classic Repair Toolbox" in macOS's app menu (Main.AppMenu.cs; code review, 2026-12-10 - Avalonia's own "About Avalonia"
// stood there until then, AppTests holding the menu itself). It shows CRT's "About" tab as a click on the tab would - and, the menu
// being outside the window, never where that click would not land: a dialog over the window, or a wait under its BusyOverlay.
// Main is built and never started, as MainWindowTests' note says: StartAsync reaches the network.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class MainAppMenuTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public MainAppMenuTests()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbook-" + Guid.NewGuid().ToString("N")));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
    }

    // Pointed somewhere disposable again rather than at the real folder or file - an EMPTY settings file, as a missing one keeps
    // what is loaded.
    public void Dispose()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbook-" + Guid.NewGuid().ToString("N")));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        this.thisWorkspace.Dispose();
    }

    [Fact]
    public void About_in_the_app_menu_shows_the_About_tab()
    {
        UiTest.Run(() =>
        {
            var window = new CRT.Main();
            window.Show();

            Assert.False(ReferenceEquals(window.MainTabControl.SelectedItem, window.AboutTabItem));
            Assert.True(window.ShowAboutFromAppMenu());
            Assert.Same(window.AboutTabItem, window.MainTabControl.SelectedItem);

            window.Close();
        });
    }

    // While the splash is up CRT's window is already the application's main window but not shown - it waits for its first board
    // (code review, 2026-12-10): "About" then neither picks its tab nor brings the hidden window forward, and the window opens on the
    // tab it would have opened on.
    [Fact]
    public void Not_before_the_window_is_shown()
    {
        UiTest.Run(() =>
        {
            var window = new CRT.Main();
            object? shown = window.MainTabControl.SelectedItem;

            Assert.False(window.ShowAboutFromAppMenu());
            Assert.Same(shown, window.MainTabControl.SelectedItem);
            Assert.False(window.IsVisible);

            window.Show();
            Assert.True(window.ShowAboutFromAppMenu());

            window.Close();
        });
    }

    // A dialog over the window takes every click on it, and the tab behind it stays as it is.
    [Fact]
    public void Not_while_a_dialog_is_open_over_the_window()
    {
        UiTest.Run(() =>
        {
            var window = new CRT.Main();
            window.Show();
            object? shown = window.MainTabControl.SelectedItem;

            var dialog = new Window();
            _ = dialog.ShowDialog(window);
            Dispatcher.UIThread.RunJobs();

            Assert.False(window.ShowAboutFromAppMenu());
            Assert.Same(shown, window.MainTabControl.SelectedItem);

            dialog.Close();
            Dispatcher.UIThread.RunJobs();
            Assert.True(window.ShowAboutFromAppMenu());

            window.Close();
        });
    }

    // A wait under the window's BusyOverlay takes every click and key - and the tab stays as it is until it ends.
    [Fact]
    public async Task Not_while_a_wait_holds_the_window()
    {
        await UiTest.RunAsync(async () =>
        {
            var window = new CRT.Main();
            window.Show();
            object? shown = window.MainTabControl.SelectedItem;

            var finish = new TaskCompletionSource();
            Task held = BusyOverlay.HoldAsync(window, "Waiting", () => finish.Task);

            Assert.False(window.ShowAboutFromAppMenu());
            Assert.Same(shown, window.MainTabControl.SelectedItem);

            finish.SetResult();
            await held;
            Assert.True(window.ShowAboutFromAppMenu());

            window.Close();
        });
    }
}
