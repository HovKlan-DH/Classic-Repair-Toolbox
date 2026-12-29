using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class AboutViewModelTests
{
    // The version Directory.Build.props sets, a pre-release's label too - without the "+<commit>"
    // a build from git adds.
    [Fact]
    public void About_shows_the_apps_version()
    {
        var page = new AboutViewModel(new RecordingNavigator());

        Assert.Equal("Version 1.1.0", page.Version);
    }

    // The app shows MAJOR.MINOR.PATCH only - never the build number App Store Connect gets (owner
    // decision, 2026-12-17) - also from an assembly without an informational version, whose own
    // version has four numbers.
    [Fact]
    public void The_version_shown_is_three_numbers_never_a_build_number()
    {
        Assert.Matches(@"^\d+\.\d+\.\d+(-[0-9A-Za-z.]+)?$", AboutViewModel.VersionOf(typeof(AboutViewModel).Assembly));

        var plain = System.Reflection.Emit.AssemblyBuilder.DefineDynamicAssembly(
            new System.Reflection.AssemblyName("Plain") { Version = new Version(1, 2, 3, 4) },
            System.Reflection.Emit.AssemblyBuilderAccess.Run);
        Assert.Equal("1.2.3", AboutViewModel.VersionOf(plain));
    }

    // The page names the device it is on: an iPhone's words are those it has had since 1.1.0, and
    // Android's name neither an iPhone nor iOS anywhere - its licences' names included.
    [Fact]
    public void The_page_names_the_device_it_is_on()
    {
        var apple = new AboutViewModel(new RecordingNavigator());
        Assert.EndsWith("the data of the Classic Repair Toolbox desktop application, on your iPhone or iPad.", apple.Intro);
        Assert.Contains("the version of the app and of iOS, the kind of processor", apple.PrivacyNote);
        Assert.Contains("the model and iOS version of your iPhone or iPad, with your email address", apple.PrivacyNote);
        Assert.Equal("Classic Repair Toolbox for iPhone and iPad - Copyright © 2026 Dennis Helligsø.", apple.Copyright);
        Assert.Equal(3, apple.PrivacyNote.Split("\n\n").Length);

        var android = new AboutViewModel(new RecordingNavigator(), DeviceWords.Android);
        Assert.EndsWith("on your phone or tablet.", android.Intro);
        Assert.Contains("the version of the app and of Android, the kind of processor", android.PrivacyNote);
        Assert.Contains("the model and Android version of your phone or tablet, with your email address", android.PrivacyNote);
        Assert.Equal("Classic Repair Toolbox for Android - Copyright © 2026 Dennis Helligsø.", android.Copyright);
        Assert.All(
            [android.Intro, android.PrivacyNote, android.Copyright, .. android.Licences.Select(licence => licence.Name)],
            text => Assert.DoesNotMatch("iPhone|iPad|iOS|Apple", text));
    }

    // *** ANDROID'S CHANGELOG TOLD OF "ADDED SUPPORT FOR IPAD", FROM BEFORE THERE WAS AN APP FOR ANDROID
    // (code review, 2026-12-29). *** It begins with the first version made for it; the iPhone's has all.
    [Fact]
    public void Each_systems_changelog_has_the_versions_it_got()
    {
        var apple = new AboutViewModel(new RecordingNavigator());
        var android = new AboutViewModel(new RecordingNavigator(), DeviceWords.Android);
        List<string?> all = apple.Changelog.Select(line => line.Version).Where(version => version is not null).ToList();

        Assert.Equal(["1.1.0", "1.0.0"], all.TakeLast(2));
        Assert.Equal(all.SkipLast(2), android.Changelog.Select(line => line.Version).Where(version => version is not null));
    }

    [Fact]
    public void Every_link_is_a_web_page_and_opens_in_the_phones_browser()
    {
        var navigator = new RecordingNavigator();
        var page = new AboutViewModel(navigator);

        foreach (LinkItem link in page.Links)
            link.OpenCommand.Execute(null);

        Assert.Equal(
            ["github.com", "classic-repair-toolbox.dk", "www.youtube.com", "discord.gg"],
            navigator.Links.Select(link => link.Host));
    }

    // Folded away until tapped (owner request, 2026-12-11).
    [Fact]
    public void Privacy_is_folded_until_tapped()
    {
        var page = new AboutViewModel(new RecordingNavigator());
        Assert.False(page.ShowsPrivacy);

        page.TogglePrivacyCommand.Execute(null);
        Assert.True(page.ShowsPrivacy);

        page.TogglePrivacyCommand.Execute(null);
        Assert.False(page.ShowsPrivacy);
    }

    // The App Store asks for the privacy policy in the app as well as in the listing.
    [Fact]
    public void The_privacy_policy_opens_on_the_web()
    {
        var navigator = new RecordingNavigator();
        var page = new AboutViewModel(navigator);

        page.PrivacyPolicy.OpenCommand.Execute(null);
        Assert.Equal("https://classic-repair-toolbox.dk/privacy/", Assert.Single(navigator.Links).AbsoluteUri);
    }

    // Folded away as Privacy is (owner request, 2026-12-11); a licence's row opens its text, the
    // app's own first, and the source code opens on GitHub.
    [Fact]
    public void Licences_are_folded_until_tapped_and_each_opens_its_text()
    {
        var navigator = new RecordingNavigator();
        var page = new AboutViewModel(navigator);
        Assert.False(page.ShowsLicences);

        page.ToggleLicencesCommand.Execute(null);
        Assert.True(page.ShowsLicences);
        Assert.Equal(Licences.On(DeviceWords.Apple).Select(licence => licence.Name), page.Licences.Select(licence => licence.Name));

        page.Licences[0].OpenCommand.Execute(null);
        LicenceViewModel own = Assert.IsType<LicenceViewModel>(Assert.Single(navigator.Pages));
        Assert.Equal("Classic Repair Toolbox for iPhone and iPad", own.Title);
        Assert.Equal("GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007", own.Paragraphs[0]);

        page.SourceCode.OpenCommand.Execute(null);
        Assert.Equal("https://github.com/HovKlan-DH/Classic-Repair-Toolbox/tree/main/mobile", Assert.Single(navigator.Links).AbsoluteUri);

        page.ToggleLicencesCommand.Execute(null);
        Assert.False(page.ShowsLicences);
    }

    [Fact]
    public void The_changelog_is_the_apps_own_newest_version_first()
    {
        var page = new AboutViewModel(new RecordingNavigator());

        Assert.Equal("1.1.0", page.Changelog[0].Version);
        Assert.Contains(page.Changelog, line => line.Kind == ChangelogLineKind.Item);
    }

    // A web address only, as every link the app opens.
    [Fact]
    public void A_changelog_line_with_a_link_opens_it_in_the_browser()
    {
        var navigator = new RecordingNavigator();
        var page = new AboutViewModel(navigator);

        page.OpenChangelogLinkCommand.Execute(new ChangelogLine(ChangelogLineKind.Item, 0, [new ChangelogSpan("Guide", Url: "https://youtu.be/abc")]));
        page.OpenChangelogLinkCommand.Execute(new ChangelogLine(ChangelogLineKind.Item, 0, [new ChangelogSpan("Local", Url: "file:///etc/passwd")]));

        Assert.Equal("https://youtu.be/abc", Assert.Single(navigator.Links).AbsoluteUri);
    }
}
