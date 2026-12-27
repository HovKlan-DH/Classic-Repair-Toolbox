using System.Xml.Linq;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.Views;

// The screen iOS shows while the app starts (src/CRT.Mobile.iOS/Resources/LaunchScreen.xib) is
// drawn from that file alone, before any of the app's code runs, so its version is written into it.
// These hold it to the app's own version, as ChangelogTests holds the changelog's: a version changed
// in Directory.Build.props fails here until the launch screen says it too.
public sealed class LaunchScreenTests
{
    private static readonly XDocument LaunchScreen =
        XDocument.Load(Repository.PathOf("src/CRT.Mobile.iOS/Resources/LaunchScreen.xib"));

    private static XElement Label(string label) =>
        LaunchScreen.Descendants("label").Single(element => (string?)element.Attribute("userLabel") == label);

    // A label's text - a plain one: a label with bold in part of its text was left with none by the
    // build, without a warning (2026-12-17).
    private static string? TextOf(string label) => (string?)LaunchScreenTests.Label(label).Attribute("text");

    private static string? FontOf(string label) =>
        (string?)LaunchScreenTests.Label(label).Element("fontDescription")?.Attribute("type");

    // "Version", then the version itself, bold - as the About page's changelog headings write it.
    [Fact]
    public void It_shows_the_apps_version_as_the_About_page_does()
    {
        Assert.Equal(new AboutViewModel(new RecordingNavigator()).Version,
                     LaunchScreenTests.TextOf("Version") + " " + LaunchScreenTests.TextOf("Version number"));
        Assert.Equal("system", LaunchScreenTests.FontOf("Version"));
        Assert.Equal("boldSystem", LaunchScreenTests.FontOf("Version number"));
        Assert.Empty(LaunchScreen.Descendants("attributedString"));
    }

    [Fact]
    public void It_shows_the_apps_name()
    {
        Assert.Equal("Classic Repair Toolbox", LaunchScreenTests.TextOf("Name"));
    }

    // Its picture is a file the iOS app bundles under the name the launch screen asks for - the
    // shared project's own icon - or iOS shows nothing in its place.
    [Fact]
    public void Its_icon_is_bundled_under_the_name_it_asks_for()
    {
        string image = (string)LaunchScreen.Descendants("imageView").Single().Attribute("image")!;
        XDocument project = XDocument.Load(Repository.PathOf("src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj"));

        XElement resource = project.Descendants("BundleResource").Single(element => (string?)element.Attribute("LogicalName") == image + ".png");

        string file = Path.Combine(Repository.PathOf("src/CRT.Mobile.iOS"), ((string)resource.Attribute("Include")!).Replace('\\', '/'));
        Assert.True(File.Exists(file), $"No {file}.");
        Assert.Equal(Repository.PathOf("src/CRT.Mobile/Assets/CRT-icon-512.png"), Path.GetFullPath(file));
    }

    // It follows the phone's light or dark mode: every colour on it is one of iOS's own system colours,
    // which have a value for each mode - a colour written out would be the same in both, and an asset
    // catalog's named colour never reached the launch screen (seen 2026-12-17). (Its <resources> repeat
    // them only for Interface Builder's preview.)
    [Fact]
    public void Every_colour_on_it_is_one_of_iOSs_own_which_follow_dark_mode()
    {
        List<XElement> colours = LaunchScreen.Descendants("objects").Descendants("color").ToList();

        Assert.NotEmpty(colours);
        Assert.All(colours, colour => Assert.False(colour.Attribute("systemColor") is null, $"Not one of iOS's own: {colour}"));
        Assert.Equal("systemBackgroundColor", (string?)LaunchScreen.Descendants("view").First().Elements("color")
                                                                   .Single(colour => (string?)colour.Attribute("key") == "backgroundColor").Attribute("systemColor"));
    }

    // The name in iOS's text colour, the version in its grey - in light mode the app's own black on white.
    [Theory]
    [InlineData("Name", "labelColor")]
    [InlineData("Version", "secondaryLabelColor")]
    [InlineData("Version number", "secondaryLabelColor")]
    public void Its_texts_are_in_iOSs_text_colours(string label, string colour)
    {
        Assert.Equal(colour, (string?)LaunchScreenTests.Label(label).Elements("color")
                                                       .Single(element => (string?)element.Attribute("key") == "textColor").Attribute("systemColor"));
    }
}
