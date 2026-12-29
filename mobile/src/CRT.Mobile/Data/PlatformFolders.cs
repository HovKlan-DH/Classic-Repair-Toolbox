namespace CRT.Mobile.Data;

// ###########################################################################################
// THE PHONE'S CACHE FOLDER, where .NET names none: on Android its InternetCache is empty, while
// Android has a folder for each app that it empties when the phone runs short of space, leaves
// out of the person's backup, and counts as "Cache" in the phone's settings. The Android app sets
// it at its start; everywhere else it is null, and .NET's own is used (App.CacheFolder).
// ###########################################################################################
public static class PlatformFolders
{
    public static string? Cache { get; set; }
}
