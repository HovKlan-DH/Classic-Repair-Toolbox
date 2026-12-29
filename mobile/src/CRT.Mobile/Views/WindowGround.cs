using Avalonia.Media;

namespace CRT.Mobile.Views;

// ###########################################################################################
// THE PHONE'S WINDOW BEHIND THE APP, in the color every page is drawn on ("Bg"), told as the app
// comes on a screen and each time its theme turns. The app covers the window, so nothing of it is
// seen on an iPhone - but Android tints its own bars with it (AndroidWindow, which sets Follow).
// ###########################################################################################
public static class WindowGround
{
    public static Action<Color> Follow { get; set; } = _ => { };
}
