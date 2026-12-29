using System.Reflection;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// THE ABOUT PAGE, opened from Settings: the app's version, who made it, the links the desktop
// CRT's About tab has (CRT.App/Tabs/About/TabAbout.axaml) - its project page, fun-facts page,
// YouTube channel and Discord - what the app keeps of you, and the app's changelog, as the
// desktop's About tab ends in its own (owner request, 2026-12-11). The words are in
// AboutPage.axaml, but for the three texts that name the device, which Android has in its own
// words (Logic/DeviceWords).
//
// The privacy note is folded away until tapped (owner request, 2026-12-11: "collapse the
// "Privacy" panel per default - it takes too much focus"), and so are the licences (owner request,
// 2026-12-11): the app's copyright and the GNU GPL's notice - which the GPL asks an app to show
// its users - its source code, and each component it is built with (Logic/Licences.cs), its text
// a tap away.
//
// The version is the one in Directory.Build.props - one number, set in one place, which the
// changelog's newest version must be (ChangelogTests).
// ###########################################################################################
public sealed partial class AboutViewModel(INavigator navigator, DeviceWords words) : PageViewModel
{
    public AboutViewModel(INavigator navigator)
        : this(navigator, DeviceWords.Here)
    {
    }

    public override string Title => "About";

    public string Version { get; } = "Version " + AboutViewModel.VersionOf(typeof(AboutViewModel).Assembly);

    // The three texts that name the device - the page's others are in AboutPage.axaml.
    public string Intro { get; } =
        $"Schematics, components, datasheets and oscilloscope baselines for diagnosing and repairing vintage computers - the data of the Classic Repair Toolbox desktop application, on your {words.Device}.";

    public string PrivacyNote { get; } =
        "The app has no account, no ads and no tracking across apps. It downloads what you open from classic-repair-toolbox.dk, and keeps a copy on the device, so it also opens without a connection. Like any web server, classic-repair-toolbox.dk writes each request - downloads and feedback - to its log with your internet address, kept for about five weeks to keep the server running and safe.\n\n" +
        $"Unless turned off in Settings, it sends anonymous usage statistics there, so the developer can see which boards and versions are used, and each board's maintainers how much it is used. Once on each day the app is used: the version of the app and of {words.System}, the kind of processor, and a random number made new every day, so two devices on one internet connection count as two - the app keeps it only until the server has answered. The server keeps these with the time they came and the country they came from, but not the random number. Each board looked at for 10 seconds: the board and when, with the same versions and processor, kept with the country. The views are sent in batches, each with a random number of its own, which the server keeps apart from the views for 60 days, so a batch sent twice counts once. The statistics never keep your internet address: the server looks the country up in a list on the server itself, then forgets the address, and its log leaves them out - unless the server could not take them in. Turned off, nothing more is sent, and what was still waiting to be sent is deleted.\n\n" +
        $"Feedback you send goes to the developer by email - your text, the app's version, and the model and {words.System} version of your {words.Device}, with your email address if you give it, and nothing more. The address is kept on this device for your next feedback.";

    public string Copyright { get; } = $"{words.AppName} - Copyright © 2026 Dennis Helligsø.";

    public IReadOnlyList<LinkItem> Links { get; } =
    [
        new LinkItem("Project page on GitHub", "https://github.com/HovKlan-DH/Classic-Repair-Toolbox", navigator),
        new LinkItem("Fun-facts", "https://classic-repair-toolbox.dk/funfacts/", navigator),
        new LinkItem("YouTube", "https://www.youtube.com/@HovKlan-DH", navigator),
        new LinkItem("Discord (accept the invite on the page)", "https://discord.gg/kVTtdvZtzE", navigator),
    ];

    // The app's versions on this system (DeviceWords.LastVersionElsewhere).
    public IReadOnlyList<ChangelogLine> Changelog { get; } =
        Logic.Changelog.After(words.LastVersionElsewhere, Logic.Changelog.Read(Logic.Changelog.ReadEmbedded()));

    // The privacy policy on the web, under the privacy note: the App Store asks for it in the app as
    // well as in the listing (guideline 5.1.1(i); owner request, 2026-12-13).
    public LinkItem PrivacyPolicy { get; } = new("Privacy policy", "https://classic-repair-toolbox.dk/privacy/", navigator);

    // The app's own source code, which the GPL has anyone who passes the app on offer too.
    public LinkItem SourceCode { get; } = new("Source code on GitHub", "https://github.com/HovKlan-DH/Classic-Repair-Toolbox/tree/main/mobile", navigator);

    public IReadOnlyList<LicenceItem> Licences { get; } = Logic.Licences.On(words).Select(licence => new LicenceItem(licence, navigator)).ToList();

    [ObservableProperty]
    public partial bool ShowsPrivacy { get; private set; }

    [ObservableProperty]
    public partial bool ShowsLicences { get; private set; }

    protected override Task LoadCoreAsync() => Task.CompletedTask;

    [RelayCommand]
    private void TogglePrivacy() => this.ShowsPrivacy = !this.ShowsPrivacy;

    [RelayCommand]
    private void ToggleLicences() => this.ShowsLicences = !this.ShowsLicences;

    // A changelog line with a link, tapped: the link's page, in the phone's browser - a web
    // address only, as every link the app opens.
    [RelayCommand]
    private Task OpenChangelogLink(ChangelogLine line) =>
        LinkItem.WebAddressOf(line.Url ?? string.Empty) is Uri address ? navigator.OpenLinkAsync(address) : Task.CompletedTask;

    // "1.1.0" (or "1.1.0-alpha.1") - the informational version without the "+<commit>" a build from
    // git adds to it; without one, the assembly's version to three numbers. Never the build number
    // (the iOS project's ApplicationVersion), which is App Store Connect's alone: the app shows
    // MAJOR.MINOR.PATCH only (owner decision, 2026-12-17).
    internal static string VersionOf(Assembly assembly)
    {
        string? version = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
                          ?? (assembly.GetName().Version is { } numbers ? $"{numbers.Major}.{numbers.Minor}.{Math.Max(0, numbers.Build)}" : null);

        return version?.Split('+')[0] is { Length: > 0 } plain ? plain : "unknown";
    }
}
