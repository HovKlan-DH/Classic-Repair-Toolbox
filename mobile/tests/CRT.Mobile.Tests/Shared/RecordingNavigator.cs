using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.Shared;

// Writes down where a tap would have taken the person using the app.
internal sealed class RecordingNavigator : INavigator
{
    public List<PageViewModel> Pages { get; } = [];

    public List<(string Path, string Title)> Files { get; } = [];

    public List<Uri> Links { get; } = [];

    public Task OpenAsync(PageViewModel page)
    {
        this.Pages.Add(page);
        return Task.CompletedTask;
    }

    public Task OpenFileAsync(string path, string title)
    {
        this.Files.Add((path, title));
        return Task.CompletedTask;
    }

    public Task OpenLinkAsync(Uri link)
    {
        this.Links.Add(link);
        return Task.CompletedTask;
    }

    // The questions asked, and the answer each gets - the action, unless told otherwise.
    public List<(string Title, string Message, string Action)> Questions { get; } = [];

    public bool Answer { get; set; } = true;

    public Task<bool> ConfirmAsync(string title, string message, string action)
    {
        this.Questions.Add((title, message, action));
        return Task.FromResult(this.Answer);
    }

    // How often the Settings page had its choices put on the app.
    public int SettingsApplied { get; private set; }

    public void ApplySettings() => this.SettingsApplied++;

    // How often "Keep screen on" was put on the phone.
    public int KeepScreenOnApplied { get; private set; }

    public void ApplyKeepScreenOn() => this.KeepScreenOnApplied++;
}
