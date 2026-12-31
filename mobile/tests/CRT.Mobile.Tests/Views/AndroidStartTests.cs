using System.Globalization;
using System.Xml.Linq;
using Avalonia.Media;
using Avalonia.Platform;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Views;

// What Android reads from the Android app's own files, before or without any of the app's code.
public sealed class AndroidStartTests
{
    private const string App = "src/CRT.Mobile.Android";

    private static readonly XNamespace Android = "http://schemas.android.com/apk/res/android";

    // iOS's own colors for the start screen's ground, its text and its second text - light, then dark.
    // They are named, not written, in the iPhone's file, and are the same on every iPhone.
    private static readonly Dictionary<string, (string Light, string Dark)> OfIos = new()
    {
        ["systemBackgroundColor"] = ("#FFFFFF", "#000000"),
        ["labelColor"] = ("#000000", "#FFFFFF"),
        ["secondaryLabelColor"] = ("#993C3C43", "#99EBEBF5"),
    };

    private static XDocument StartScreen => XDocument.Load(Repository.PathOf($"{App}/Resources/layout/start_screen.xml"));

    private static XDocument IphonesStartScreen => XDocument.Load(Repository.PathOf("src/CRT.Mobile.iOS/Resources/LaunchScreen.xib"));

    private static XElement View(string id) =>
        AndroidStartTests.StartScreen.Descendants().Single(e => (string?)e.Attribute(Android + "id") == "@+id/" + id);

    private static XElement IphonesView(string label) =>
        AndroidStartTests.IphonesStartScreen.Descendants().Single(e => (string?)e.Attribute("userLabel") == label);

    private static double Dp(XElement view, string attribute)
    {
        string size = (string?)view.Attribute(Android + attribute) ?? "0dp";
        Assert.EndsWith("dp", size);
        return double.Parse(size[..^2], CultureInfo.InvariantCulture);
    }

    // How far below the middle of the screen a view's own middle is.
    private static double BelowMiddle(XElement view)
    {
        Assert.Equal("center", (string?)view.Attribute(Android + "layout_gravity"));
        return AndroidStartTests.Dp(view, "layout_marginTop") - AndroidStartTests.Dp(view, "layout_marginBottom");
    }

    private static double Constant(string id) =>
        (double)AndroidStartTests.IphonesStartScreen.Descendants("constraint").Single(e => (string?)e.Attribute("id") == id).Attribute("constant")!;

    private static double Height(string label) =>
        (double)AndroidStartTests.IphonesView(label).Elements("rect").Single().Attribute("height")!;

    // *** THE START SCREEN IS THE IPHONE'S (owner request, 2026-12-30: "make sure the apps are identical
    // and always use iPhone as reference"). *** Each place is worked out from the iPhone's file, so a
    // measure, a text or a size changed there fails here until Android has it too.
    [Fact]
    public void The_start_screen_has_everything_where_the_iphones_has_it()
    {
        double name = AndroidStartTests.Constant("Nam-cy-cst");
        double icon = name - (AndroidStartTests.Height("Name") / 2) - AndroidStartTests.Constant("Lgo-bt-cst") - (AndroidStartTests.Constant("Lgo-ht-cst") / 2);
        double version = name + (AndroidStartTests.Height("Name") / 2) + AndroidStartTests.Constant("Vrs-tp-cst") + (AndroidStartTests.Height("Version line") / 2);

        Assert.Equal(icon, AndroidStartTests.BelowMiddle(AndroidStartTests.View("start_icon")));
        Assert.Equal(AndroidStartTests.Constant("Lgo-wd-cst"), AndroidStartTests.Dp(AndroidStartTests.View("start_icon"), "layout_width"));
        Assert.Equal(AndroidStartTests.Constant("Lgo-ht-cst"), AndroidStartTests.Dp(AndroidStartTests.View("start_icon"), "layout_height"));
        Assert.Equal(name, AndroidStartTests.BelowMiddle(AndroidStartTests.View("start_name")));
        Assert.Equal(AndroidStartTests.Constant("Nam-ld-cst"), AndroidStartTests.Dp(AndroidStartTests.View("start_name"), "layout_marginStart"));
        Assert.Equal(AndroidStartTests.Constant("Nam-tr-cst"), AndroidStartTests.Dp(AndroidStartTests.View("start_name"), "layout_marginEnd"));
        Assert.Equal(version, AndroidStartTests.BelowMiddle(AndroidStartTests.View("start_version").Parent!));
        Assert.Equal(AndroidStartTests.Constant("Vrs-nl-cst"), AndroidStartTests.Dp(AndroidStartTests.View("start_version_number"), "layout_marginStart"));
    }

    // Android 10 and 11 show the icon alone from the very tap, so it stands where the start screen has it.
    [Fact]
    public void The_first_picture_of_older_phones_has_the_icon_in_the_same_place()
    {
        XElement icon = XDocument.Load(Repository.PathOf($"{App}/Resources/drawable/start_picture.xml")).Descendants("item").Last();

        Assert.Equal("center", (string?)icon.Attribute(Android + "gravity"));
        Assert.Equal(AndroidStartTests.Dp(AndroidStartTests.View("start_icon"), "layout_width"), AndroidStartTests.Dp(icon, "width"));
        Assert.Equal(AndroidStartTests.BelowMiddle(AndroidStartTests.View("start_icon")), -AndroidStartTests.Dp(icon, "bottom") / 2);
    }

    // The version's number is put in as the app starts, from the version Android has for it.
    [Theory]
    [InlineData("start_name", "Name", "autoSizeMaxTextSize")]
    [InlineData("start_version", "Version", "textSize")]
    [InlineData("start_version_number", "Version number", "textSize")]
    public void Its_texts_are_the_iphones(string id, string label, string size)
    {
        XElement view = AndroidStartTests.View(id), iphones = AndroidStartTests.IphonesView(label);
        XElement font = iphones.Element("fontDescription")!;

        Assert.Equal(id == "start_version_number" ? null : (string?)iphones.Attribute("text"), (string?)view.Attribute(Android + "text"));
        Assert.Equal((double)font.Attribute("pointSize")!, AndroidStartTests.Dp(view, size));
        Assert.Equal((string?)font.Attribute("type") == "boldSystem" ? "@font/inter_bold" : "@font/inter_regular", (string?)view.Attribute(Android + "fontFamily"));
    }

    [Theory]
    [InlineData("Name", "start_name")]
    [InlineData("Version", "start_version")]
    [InlineData("Version number", "start_version")]
    [InlineData("", "start_ground")]
    public void Its_colors_are_the_iphones_in_light_and_in_dark_mode(string label, string color)
    {
        XElement named = label.Length > 0
            ? AndroidStartTests.IphonesView(label)
            : AndroidStartTests.IphonesStartScreen.Descendants("view").First();
        string key = label.Length > 0 ? "textColor" : "backgroundColor";
        (string light, string dark) = AndroidStartTests.OfIos[(string)named.Elements("color").Single(e => (string?)e.Attribute("key") == key).Attribute("systemColor")!];

        static Color ColorIn(string folder, string name) => Color.Parse(
            XDocument.Load(Repository.PathOf($"{App}/Resources/{folder}/colors.xml")).Descendants("color").Single(e => (string?)e.Attribute("name") == name).Value);

        Assert.Equal(Color.Parse(light), ColorIn("values", color));
        Assert.Equal(Color.Parse(dark), ColorIn("values-night", color));
    }

    // The app's own font, which Android can only read from a file of the app's: Avalonia's very own, so
    // a new Avalonia with a newer Inter needs the two files again (Avalonia.Fonts.Inter's Assets).
    [Theory]
    [InlineData("inter_regular", "Inter-Regular")]
    [InlineData("inter_bold", "Inter-Bold")]
    public void Its_font_is_the_one_the_app_is_drawn_in(string file, string asset) => UiTest.Run(() =>
    {
        using Stream own = AssetLoader.Open(new Uri($"avares://Avalonia.Fonts.Inter/Assets/{asset}.ttf"));
        using var bytes = new MemoryStream();
        own.CopyTo(bytes);

        Assert.Equal(bytes.ToArray(), File.ReadAllBytes(Repository.PathOf($"{App}/Resources/font/{file}.ttf")));
    });

    // *** MADE BEFORE AVALONIA, OR IT COMES WHEN IT IS NO LONGER NEEDED. *** Android makes the application
    // before any screen, and Avalonia's then starts the whole app - so it must do nothing by itself, and
    // the app is made once the start screen is on its way. No test runs the Android app, so its start is read.
    [Fact]
    public void The_app_is_made_after_the_start_screen()
    {
        string application = File.ReadAllText(Repository.PathOf($"{App}/MainApplication.cs"));
        string screen = File.ReadAllText(Repository.PathOf($"{App}/MainActivity.cs"));
        string[] steps = ["AndroidStartScreen.Show(this);", ".MakeReady();", "base.OnCreate(savedInstanceState);", ".HideWhenDrawn();"];
        List<int> places = steps.Select(step => screen.IndexOf(step, StringComparison.Ordinal)).ToList();

        Assert.Matches("public override void OnCreate\\(\\)\\s*\\{\\s*\\}", application);
        Assert.DoesNotContain(-1, places);
        Assert.Equal(places.Order(), places);
    }

    // *** AN APP LEFT WHILE IT STARTED WOKE THE PHONE 60 TIMES A SECOND (code review, 2026-12-31). *** The start
    // screen looks at each frame whether the app has drawn, and an app that is not on the screen draws
    // nothing: so it looks only from when the app comes to the screen until it leaves it.
    [Fact]
    public void The_start_screen_looks_for_the_app_only_while_it_is_on_the_screen()
    {
        string screen = File.ReadAllText(Repository.PathOf($"{App}/MainActivity.cs"));

        Assert.Matches("void OnStart\\(\\)\\s*\\{[^}]*startScreen\\?\\.HideWhenDrawn\\(\\);", screen);
        Assert.Matches("void OnStop\\(\\)\\s*\\{[^}]*startScreen\\?\\.StopLooking\\(\\);", screen);
    }

    // *** WHITE FOR TWO SECONDS, THEN THE DARK APP, on an Android 10 phone in light mode with Dark chosen in
    // Settings (code review, 2026-12-31). *** Android 12 and later keep the app's theme once told; for those
    // before, the app keeps it itself, and its start screen is drawn in it.
    [Fact]
    public void The_start_screen_is_in_the_apps_theme_on_older_phones_too()
    {
        string screen = File.ReadAllText(Repository.PathOf($"{App}/AndroidStartScreen.cs"));

        Assert.Contains("new ContextThemeWrapper(AndroidLaunchScreen.InTheme(", screen, StringComparison.Ordinal);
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
