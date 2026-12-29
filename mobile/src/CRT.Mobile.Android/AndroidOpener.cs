using Android.Content;
using Android.Webkit;
using AndroidX.Core.Content;
using CRT.Mobile.Views;

namespace CRT.Mobile.Android;

// ###########################################################################################
// FILES AND LINKS IN THE PHONE'S OWN APPS (PlatformOpener has why). Android shows no file itself:
// a PDF opens in the app the person reads PDFs in. The file stays in the app's own folder, and
// that app may read this one file while it shows it (AndroidX's FileProvider, named in
// AndroidManifest.xml) - under the title the person tapped, as its name on the phone is a
// checksum. Avalonia's launcher hands over the bare path, which no app can read (12.2.1,
// AndroidLauncher.LaunchFileAsync). A phone with no app for it says so.
// ###########################################################################################
internal sealed class AndroidOpener(Context context) : IPlatformOpener
{
    public Task<bool> OpenFileAsync(string path, string title)
    {
        string extension = Path.GetExtension(path);
        string type = MimeTypeMap.Singleton?.GetMimeTypeFromExtension(extension.TrimStart('.').ToLowerInvariant()) ?? "*/*";
        string name = title.EndsWith(extension, StringComparison.OrdinalIgnoreCase) ? title : title + extension;
        var intent = new Intent(Intent.ActionView);
        intent.SetDataAndType(FileProvider.GetUriForFile(context, $"{context.PackageName}.files", new Java.IO.File(path), name), type);
        intent.AddFlags(ActivityFlags.GrantReadUriPermission);

        return Task.FromResult(this.Start(intent, "No app on this device can open this file."));
    }

    public Task<bool> OpenLinkAsync(System.Uri link) =>
        Task.FromResult(this.Start(new Intent(Intent.ActionView, global::Android.Net.Uri.Parse(link.AbsoluteUri)), "No app on this device can open this link."));

    private bool Start(Intent intent, string nothingOpensIt)
    {
        try
        {
            context.StartActivity(intent.AddFlags(ActivityFlags.NewTask));
            return true;
        }
        catch (ActivityNotFoundException)
        {
            Toast.MakeText(context, nothingOpensIt, ToastLength.Long)?.Show();
            return false;
        }
    }
}
