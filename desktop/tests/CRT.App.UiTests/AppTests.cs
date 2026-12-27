using Avalonia;
using Avalonia.Controls;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// CRT.App itself, as App.axaml makes it - the headless test app IS CRT.App with its startup left out (TestAppBuilder.cs).
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class AppTests
{
    // THE APPLICATION'S NAME IS CRT'S (owner report, 2026-12-10, CRT run on a Mac: the menu bar read "Avalonia Application").
    // Avalonia's macOS backend names the process after Application.Name - the menu bar's name and its "Hide" and "Quit" items,
    // in a released app bundle too, over the bundle's own CFBundleName - and with none set it is Avalonia's default. The same
    // words as the bundle's CFBundleName and Velopack's --packTitle in build-and-release.yml.
    [Fact]
    public void The_application_is_named_Classic_Repair_Toolbox()
    {
        UiTest.Run(() => Assert.Equal("Classic Repair Toolbox", Application.Current!.Name));
    }

    // THE APP MENU IS CRT'S (code review, 2026-12-10): with no menu of the Application's own, Avalonia's macOS backend makes one
    // holding "About Avalonia", which opens Avalonia's own dialog under CRT's name (AvaloniaNativeMenuExporter.CreateDefaultAppMenu,
    // 12.2.1). CRT's holds its own About alone - on a Mac Avalonia adds "Services", "Hide", "Show All" and "Quit" after whatever
    // the menu holds (PopulateStandardOSXMenuItems), so none goes. Main.AppMenu.cs is what the item does.
    [Fact]
    public void The_macOS_app_menu_offers_CRTs_About_and_nothing_of_Avalonia()
    {
        UiTest.Run(() =>
        {
            NativeMenu menu = Assert.IsType<NativeMenu>(NativeMenu.GetMenu(Application.Current!));
            NativeMenuItem about = Assert.IsType<NativeMenuItem>(Assert.Single(menu.Items));
            Assert.Equal("About Classic Repair Toolbox", about.Header);
        });
    }
}
