namespace CRT.Mobile.Logic;

// ###########################################################################################
// WHAT THE APP CALLS ITSELF AND THE DEVICE IT IS ON (the About page and its licences): "Classic
// Repair Toolbox for iPhone and iPad" on "your iPhone or iPad", and on Android its own words -
// the name each is known by in its store. Everywhere else - the desktop preview, the tests - it
// says the iPhone's.
// ###########################################################################################
public sealed record DeviceWords(string AppName, string Device, string System)
{
    public static DeviceWords Apple { get; } = new("Classic Repair Toolbox for iPhone and iPad", "iPhone or iPad", "iOS");

    public static DeviceWords Android { get; } = new("Classic Repair Toolbox for Android", "phone or tablet", "Android");

    public static DeviceWords Here { get; } = OperatingSystem.IsAndroid() ? DeviceWords.Android : DeviceWords.Apple;
}
