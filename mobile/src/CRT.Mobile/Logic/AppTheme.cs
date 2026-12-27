using Avalonia.Styling;

namespace CRT.Mobile.Logic;

// ###########################################################################################
// THE APP'S LOOK, CHOSEN IN SETTINGS (owner request, 2026-12-11: "it should be possible to select
// either Light or Dark theme, like in the CRT application"). Light and Dark as the desktop CRT
// has them, and System - the phone's own light or dark mode, what an iPhone app is expected to
// follow, and what this app did before the choice came. System is the default; a stored theme
// this app does not know reads as System.
// ###########################################################################################
public static class AppTheme
{
    public const string System = "System";
    public const string Light = "Light";
    public const string Dark = "Dark";

    public static IReadOnlyList<string> All { get; } = [AppTheme.System, AppTheme.Light, AppTheme.Dark];

    public static string Normalize(string? theme) =>
        AppTheme.All.FirstOrDefault(known => string.Equals(known, theme?.Trim(), StringComparison.OrdinalIgnoreCase)) ?? AppTheme.System;

    public static ThemeVariant VariantOf(string? theme) => AppTheme.Normalize(theme) switch
    {
        AppTheme.Light => ThemeVariant.Light,
        AppTheme.Dark => ThemeVariant.Dark,
        _ => ThemeVariant.Default,
    };
}
