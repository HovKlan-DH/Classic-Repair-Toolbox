namespace CRT.Mobile.Views;

// ###########################################################################################
// WHETHER THE PHONE IS IN DARK MODE NOW, for Settings' theme "System" (MainView.ApplyTheme), where
// Avalonia does not know it. The Android app sets IsDark and tells of each turn (AndroidTheme has
// why). Everywhere else IsDark answers null, and "System" is what Avalonia itself says.
// ###########################################################################################
public static class PhoneTheme
{
    public static Func<bool?> IsDark { get; set; } = () => null;

    // The phone has turned light or dark.
    public static event Action? Turned;

    public static void Turn() => PhoneTheme.Turned?.Invoke();
}
