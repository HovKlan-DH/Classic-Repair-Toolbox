using System.Xml.Linq;
using Avalonia.Media;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Views;

// What Android reads from the Android app's own files, before or without any of the app's code.
public sealed class AndroidStartTests
{
    private const string App = "src/CRT.Mobile.Android";

    private static readonly XNamespace Xaml = "http://schemas.microsoft.com/winfx/2006/xaml";
    private static readonly XNamespace Android = "http://schemas.android.com/apk/res/android";

    // The start screen is on the ground the first page is drawn on, in both themes, or the app
    // blinks as it opens (Resources/values and values-night).
    [Theory]
    [InlineData("Light", "values")]
    [InlineData("Dark", "values-night")]
    public void The_start_screen_has_the_apps_own_ground(string theme, string folder)
    {
        XDocument resources = XDocument.Load(Repository.PathOf("src/CRT.Mobile/Themes/Resources.axaml"));
        XElement themed = resources.Descendants().Single(e => e.Name.LocalName == "ResourceDictionary" && (string?)e.Attribute(Xaml + "Key") == theme);
        string ground = themed.Elements().Single(e => (string?)e.Attribute(Xaml + "Key") == "Bg").Value;

        XDocument colors = XDocument.Load(Repository.PathOf($"{App}/Resources/{folder}/colors.xml"));
        string start = colors.Descendants("color").Single(e => (string?)e.Attribute("name") == "start_ground").Value;

        Assert.Equal(Color.Parse(ground), Color.Parse(start));
    }

    // Another app may read the boards' downloaded files, which it is asked to open - and nothing
    // else the app keeps: not the board files, the settings or what waits to be sent.
    [Fact]
    public void Only_the_boards_downloaded_files_can_be_read_by_another_app()
    {
        XElement shared = XDocument.Load(Repository.PathOf($"{App}/Resources/xml/shared_files.xml")).Root!.Elements().Single();
        string stored = DataTree.StoredFilePath(new string('a', 64), "Datasheet.pdf");

        Assert.Equal("cache-path", shared.Name.LocalName);
        Assert.Equal("CRT-Mobile/" + stored.Split('/')[0] + "/", (string?)shared.Attribute("path"));

        XElement provider = XDocument.Load(Repository.PathOf($"{App}/AndroidManifest.xml")).Descendants("provider").Single();
        Assert.Equal("false", (string?)provider.Attribute(Android + "exported"));
    }

    // Nothing the app keeps leaves the phone, as About and the privacy policy say: not to the person's
    // Google account, and not to a new phone. Android copies both ways unless told not to, and from
    // Android 12 on "allowBackup" alone does not stop the second.
    [Fact]
    public void The_phone_backs_nothing_of_the_app_up()
    {
        XElement application = XDocument.Load(Repository.PathOf($"{App}/AndroidManifest.xml")).Descendants("application").Single();
        Assert.Equal("false", (string?)application.Attribute(Android + "allowBackup"));
        Assert.Equal("@xml/no_backup", (string?)application.Attribute(Android + "dataExtractionRules"));

        XElement rules = XDocument.Load(Repository.PathOf($"{App}/Resources/xml/no_backup.xml")).Root!;
        Assert.Equal(["cloud-backup", "device-transfer"], rules.Elements().Select(way => way.Name.LocalName));
        Assert.All(rules.Elements(), way =>
        {
            Assert.All(way.Elements(), rule => Assert.Equal(("exclude", "."), (rule.Name.LocalName, (string?)rule.Attribute("path"))));
            Assert.Equal(["database", "external", "file", "root", "sharedpref"], way.Elements().Select(rule => (string?)rule.Attribute("domain")).Order());
        });
    }

    // Android 13 and later can give every icon the wallpaper's color, and leave one without a
    // single-color picture as it is.
    [Fact]
    public void Its_icon_has_a_picture_in_one_color()
    {
        XElement icon = XDocument.Load(Repository.PathOf($"{App}/Resources/mipmap-anydpi/ic_launcher.xml")).Root!;
        string picture = (string?)icon.Element("monochrome")?.Attribute(Android + "drawable") ?? string.Empty;

        Assert.StartsWith("@drawable/", picture);
        Assert.True(File.Exists(Repository.PathOf($"{App}/Resources/drawable/{picture["@drawable/".Length..]}.xml")));
    }

    // *** ANDROID'S OWN HANDLER FAILS IN A WAY THE APP DOES NOT CATCH, AND CAN WAIT FOR EVER
    // (PlatformHttp.DotNet, 2026-12-29) *** - and it is what an HttpClient is given there when nothing
    // else is named. And .NET's asks Android for no proxy, so it is told the phone's. No test runs the
    // Android app, so its start is read.
    [Fact]
    public void Its_requests_go_through_dotnets_own_handler_and_the_phones_proxy()
    {
        string start = File.ReadAllText(Repository.PathOf($"{App}/MainApplication.cs"));
        Assert.Contains("PlatformHttp.Handler = () => PlatformHttp.DotNet(new AndroidProxy());", start, StringComparison.Ordinal);
    }

    // Android takes no "-" in an application id, so it is the iPhone app's with "_" for it - and it
    // can never change once the app is in Google Play.
    [Fact]
    public void Its_id_is_the_iphone_apps_as_android_can_write_it()
    {
        static string IdOf(string project) =>
            XDocument.Load(Repository.PathOf(project)).Descendants("ApplicationId").First().Value;

        string android = IdOf($"{App}/CRT.Mobile.Android.csproj");

        Assert.Equal(IdOf("src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj").Replace('-', '_'), android);
        Assert.Matches("^[a-z][a-z0-9_]*(\\.[a-z][a-z0-9_]*)+$", android);
    }
}
