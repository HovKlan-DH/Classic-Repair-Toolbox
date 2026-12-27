using Avalonia;

namespace CRT.Mobile.Desktop;

internal static class Program
{
    // Nothing that needs Avalonia, or a synchronisation context, may run before AppMain.
    [STAThread]
    public static void Main(string[] args) => Program.BuildAvaloniaApp().StartWithClassicDesktopLifetime(args);

    // Also what the XAML previewer of an IDE starts.
    public static AppBuilder BuildAvaloniaApp() =>
        AppBuilder.Configure<App>()
            .UsePlatformDetect()
            .WithInterFont()
            .LogToTrace();
}
