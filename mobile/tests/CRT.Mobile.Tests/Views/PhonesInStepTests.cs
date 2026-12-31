using System.Reflection;
using System.Text.RegularExpressions;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Views;

// ###########################################################################################
// THE ANDROID APP IN STEP WITH THE iPHONE'S (owner request, 2026-12-30: "I want the two mobile
// versions to be in sync, always making the iPhone in charge, as this is where I will do my
// development"). Every page, text and rule is the shared project's, so a change there is in both. What
// only a phone can do is handed to it by each app - a static property of the shared project, set as the
// app starts - and one set for the iPhone alone builds, passes every other test, and leaves Android
// without it. No test runs either app, so their sources are read.
//
// One that belongs to one kind of phone goes on its list here, with why.
// ###########################################################################################
public sealed class PhonesInStepTests
{
    private static readonly Dictionary<string, string> ForTheIphoneAlone = new()
    {
        ["WindowControls.Width"] = "an iPad's window has its three dots inside the app",
        ["StatusBar.KeepBelow"] = "UIKit gives an iPad turned sideways a safe area lower than its status bar",
    };

    private static readonly Dictionary<string, string> ForAndroidAlone = new()
    {
        ["PlatformFolders.Cache"] = ".NET names no cache folder on Android",
        ["TapFeedback.ByHand"] = "Avalonia asks there for a click and a vibration many phones do not give",
        ["PhoneTheme.IsDark"] = "Avalonia takes the app's own theme for the phone's there",
        ["WindowGround.Follow"] = "Android tints its own bars with the window behind the app",
    };

    [Fact]
    public void What_the_iphone_app_hands_over_the_android_app_does_too()
    {
        HashSet<string> all = PhonesInStepTests.HandedOver();
        HashSet<string> iphone = PhonesInStepTests.SetIn("src/CRT.Mobile.iOS", all);
        HashSet<string> android = PhonesInStepTests.SetIn("src/CRT.Mobile.Android", all);

        // Guards the reading itself: with nothing found, nothing could be missing.
        Assert.Contains("PlatformOpener.Current", iphone.Intersect(android));

        Assert.Equal(PhonesInStepTests.ForTheIphoneAlone.Keys.Order(), iphone.Except(android).Order());
        Assert.Equal(PhonesInStepTests.ForAndroidAlone.Keys.Order(), android.Except(iphone).Order());
        Assert.Empty(all.Except(iphone).Except(android));
    }

    // Directory.Build.props' one version, never one of its own.
    [Theory]
    [InlineData("src/CRT.Mobile.iOS/CRT.Mobile.iOS.csproj")]
    [InlineData("src/CRT.Mobile.Android/CRT.Mobile.Android.csproj")]
    public void Both_apps_have_the_one_version(string project)
    {
        string text = File.ReadAllText(Repository.PathOf(project));

        Assert.Matches(@"<ApplicationDisplayVersion>.*\$\(Version\).*</ApplicationDisplayVersion>", text);
        Assert.DoesNotContain("<Version>", text, StringComparison.Ordinal);
    }

    // "AutoLock.Pause": every static property of the shared project anybody may set.
    private static HashSet<string> HandedOver() =>
        typeof(App).Assembly.GetTypes()
            .Where(type => type.IsPublic)
            .SelectMany(type => type.GetProperties(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Where(property => property.SetMethod is { IsPublic: true })
            .Select(property => $"{property.DeclaringType!.Name}.{property.Name}")
            .ToHashSet();

    // Those an app gives a value, a line commented out not counted.
    private static HashSet<string> SetIn(string app, HashSet<string> all)
    {
        string source = string.Join('\n', Directory.GetFiles(Repository.PathOf(app), "*.cs").Select(File.ReadAllText));
        return all.Where(name => Regex.IsMatch(source, $@"^[ \t]*{Regex.Escape(name)} = ", RegexOptions.Multiline)).ToHashSet();
    }
}
