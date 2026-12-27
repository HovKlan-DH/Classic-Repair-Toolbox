using System.Text.RegularExpressions;
using Avalonia;
using Avalonia.Styling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// Every colour the shared table (desktop/src/CRT.App/Controls/BoardTable) names resolves in THIS application, light and dark.
//
// The table borrows some of its colours from whichever application hosts it - Table_Bg and
// Table_BorderRowLine, the Button_Ok_* green of "Save changes" (through the Accept class). A key named by the table and
// defined nowhere here compiles, runs and draws nothing: a missing DynamicResource is silently
// tolerated.
//
// The same is asked of the Maintainer tab's own markup (2026-09-29): it was the separate CRT
// Maintainer application, whose MaintainerApp.axaml defined its colours; they live in CRT's
// App.axaml now, and a key left behind there would draw nothing here.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class SharedTableColourKeysTests
{
    private static IReadOnlyList<string> KeysTheTableNames() =>
        SharedTableColourKeysTests.KeysNamedIn(Path.Combine("desktop", "src", "CRT.App", "Controls", "BoardTable"));

    private static IReadOnlyList<string> KeysTheMaintainerTabNames() =>
        SharedTableColourKeysTests.KeysNamedIn(Path.Combine("desktop", "src", "CRT.App", "Tabs", "Maintainer"));

    // Every {DynamicResource X} in the .axaml files of one repository folder.
    private static IReadOnlyList<string> KeysNamedIn(string relative)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);

        while (directory is not null && !Directory.Exists(Path.Combine(directory.FullName, relative)))
            directory = directory.Parent;

        Assert.NotNull(directory);

        return Directory.GetFiles(Path.Combine(directory.FullName, relative), "*.axaml")
            .SelectMany(file => Regex.Matches(File.ReadAllText(file), @"\{DynamicResource\s+([A-Za-z0-9_]+)\s*\}").Select(match => match.Groups[1].Value))
            .Distinct(StringComparer.Ordinal)
            .ToList();
    }

    private static void AssertResolvesInBothThemes(IReadOnlyList<string> keys) =>
        UiTest.Run(() =>
        {
            Application app = Application.Current!;

            foreach (ThemeVariant theme in new[] { ThemeVariant.Light, ThemeVariant.Dark })
            {
                List<string> missing = keys.Where(key => !app.TryGetResource(key, theme, out _)).ToList();

                Assert.True(missing.Count == 0, $"{theme}: {string.Join(", ", missing)}");
            }
        });

    // ###########################################################################################
    // *** THE MAINTAINER TAB'S OWN MARKUP (2026-09-29). *** The mode buttons and their badges have
    // colours of their own, which moved from the separate application's MaintainerApp.axaml into
    // CRT's App.axaml. Fails if one is dropped, or if the tab ever names a colour CRT does not
    // define. (The decision buttons named Button_Ok_*/Button_Cancel_* here until 2026-10-13; they
    // wear the Accept and Danger classes now - ButtonColourTests.)
    // ###########################################################################################
    [Fact]
    public void Every_colour_the_maintainer_tab_names_resolves_in_both_themes()
    {
        IReadOnlyList<string> keys = KeysTheMaintainerTabNames();

        // A parse that found nothing cannot pass: two of the keys that came over from the separate
        // application. (Badge_Attention_Bg was one until 2026-11-27, when the screen tabs' badge styles
        // moved to App.axaml - the "Oscilloscope" tab's "Collections" wears one too; ThemeContrastTests
        // resolves it in both themes.)
        Assert.Contains("Queue_Divider", keys);
        Assert.Contains("Badge_NewBoard_Bg", keys);

        SharedTableColourKeysTests.AssertResolvesInBothThemes(keys);
    }

    [Fact]
    public void Every_colour_the_shared_table_names_resolves_in_both_themes()
    {
        IReadOnlyList<string> keys = KeysTheTableNames();

        // The parse found both kinds: a key the host lends, and one of the table's own.
        Assert.Contains("Table_Bg", keys);
        Assert.Contains("BoardTable_Header_Bg", keys);

        SharedTableColourKeysTests.AssertResolvesInBothThemes(keys);
    }
}
