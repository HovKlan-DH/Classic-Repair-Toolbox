using Avalonia.Styling;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Tests.Logic;

public sealed class AppThemeTests
{
    [Theory]
    [InlineData("Light", "Light")]
    [InlineData(" dark ", "Dark")]
    [InlineData("System", "Default")]
    [InlineData("Sepia", "Default")]
    [InlineData(null, "Default")]
    public void Each_theme_is_its_variant_and_anything_else_follows_the_phone(string? theme, string variant)
    {
        Assert.Equal(variant, AppTheme.VariantOf(theme).Key);
    }

    // Where the platform says the phone's own mode (Views/PhoneTheme), "System" is that mode - and
    // a theme chosen stays the one chosen.
    [Theory]
    [InlineData("System", true, "Dark")]
    [InlineData("System", false, "Light")]
    [InlineData("Sepia", true, "Dark")]
    [InlineData("Light", true, "Light")]
    [InlineData("Dark", false, "Dark")]
    public void System_is_the_phones_own_mode_where_it_is_known(string theme, bool phoneIsDark, string variant)
    {
        Assert.Equal(variant, AppTheme.VariantOf(theme, phoneIsDark).Key);
    }

    [Fact]
    public void A_stored_theme_reads_in_the_apps_own_spelling()
    {
        Assert.Equal(AppTheme.Dark, AppTheme.Normalize("DARK"));
        Assert.Equal(AppTheme.System, AppTheme.Normalize(""));
        Assert.Equal(ThemeVariant.Light, AppTheme.VariantOf(AppTheme.Normalize("light")));
    }
}
