namespace CRT.Mobile.Logic;

// ###########################################################################################
// AN ANDROID PHONE'S NAME, from the maker and model it gives an app ("samsung", "SM-A176B"):
// "Samsung SM-A176B", for the feedback mail's "Hardware:" line. Android has no list of what each
// model is sold as, and there are thousands, so the code stands as it is - the developer can look
// it up. Some makers put their name in the model too ("HTC", "HTC One"), said once then.
// ###########################################################################################
public static class AndroidDevices
{
    public static string NameOf(string? maker, string? model)
    {
        string by = maker?.Trim() ?? string.Empty;
        string code = model?.Trim() ?? string.Empty;
        string name = by.Length == 0 || code.StartsWith(by, StringComparison.OrdinalIgnoreCase) ? code : $"{by} {code}".Trim();

        return name.Length == 0 ? "Android" : char.ToUpperInvariant(name[0]) + name[1..];
    }
}
