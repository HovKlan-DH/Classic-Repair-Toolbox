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

    [Fact]
    public void A_stored_theme_reads_in_the_apps_own_spelling()
    {
        Assert.Equal(AppTheme.Dark, AppTheme.Normalize("DARK"));
        Assert.Equal(AppTheme.System, AppTheme.Normalize(""));
        Assert.Equal(ThemeVariant.Light, AppTheme.VariantOf(AppTheme.Normalize("light")));
    }
}
