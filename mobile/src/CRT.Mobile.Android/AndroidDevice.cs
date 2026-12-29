using Android.OS;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Android;

// ###########################################################################################
// WHICH PHONE, AND WHICH ANDROID - for the feedback mail's "Hardware:" and "OS:" lines
// (Data/ThisDevice): the maker's name and model code, "Samsung SM-A176B". Never the name the
// phone was given in its settings, which can hold a person's.
// ###########################################################################################
internal static class AndroidDevice
{
    public static void Tell()
    {
        ThisDevice.ModelCode = AndroidDevices.NameOf(Build.Manufacturer, Build.Model);
        ThisDevice.OsVersion = $"Android {Build.VERSION.Release}";
    }
}
