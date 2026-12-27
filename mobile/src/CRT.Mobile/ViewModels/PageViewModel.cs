using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;

namespace CRT.Mobile.ViewModels;

// Where a tap takes the person using the app, and what it changes of the app - the MainView
// does it.
public interface INavigator
{
    // A page of this app, pushed on the navigation stack.
    Task OpenAsync(PageViewModel page);

    // A file on the phone (a datasheet), in the phone's own viewer, under `title`.
    Task OpenFileAsync(string path, string title);

    // A web page, in the phone's browser - http and https only (LinkItem).
    Task OpenLinkAsync(Uri link);

    // A question asked in a popup over the whole screen, as an iPhone asks before deleting: true
    // when `action` ("Delete") is tapped, false for Cancel.
    Task<bool> ConfirmAsync(string title, string message, string action);

    // Puts what the Settings page chose (PhoneSettings) on the app at once: the theme, and what a
    // tap gives.
    void ApplySettings();

    // Puts "Keep screen on" (PhoneSettings.KeepScreenOn) on the phone at once - that alone: the
    // whole of ApplySettings restyled every control and could send another check-in (code review,
    // 2026-12-15).
    void ApplyKeepScreenOn();
}

// ###########################################################################################
// WHAT EVERY PAGE HAS: a title, its loading, a problem with "Try again" when loading failed,
// and a notice when it shows the copy saved on the phone. LoadCommand runs once when the page
// is opened (MainView.OpenAsync), and again from "Try again".
//
// A page leaving the stack is disposed: whatever it is still loading is cancelled, and what it
// holds (pictures) let go.
// ###########################################################################################
public abstract partial class PageViewModel : ObservableObject, IDisposable
{
    // "This device", not "this phone": from version 1.1.0 the app runs on the iPad too.
    public const string NoConnectionNotice = "No connection - showing what was saved on this device.";

    // The server is there but answered with an error, or with something that is not the data -
    // the connection is not what to check (2026-12-11).
    public const string ServerFailingNotice = "classic-repair-toolbox.dk is not answering properly - showing what was saved on this device.";

    // On mobile data with Settings' "Download over Wi-Fi only" (DataClient.UpdatesWait).
    public const string UpdatesWaitForWifiNotice = "On mobile data - showing what was saved on this device. Updates wait for Wi-Fi, as Settings asks.";

    private readonly CancellationTokenSource closing = new();

    // How many loads were started (RunAsync).
    private int runs;

    public abstract string Title { get; }

    // A smaller line over the title: the board a page is on - "Commodore 64 | 250407 (long
    // board)", as the lists named it (owner request, 2026-12-11: "two lines (board should be
    // smaller text)", the smaller one first, as it "comes prior to the other information"). Null
    // for a page that is on no board.
    public virtual string? Subtitle => null;

    [ObservableProperty]
    public partial bool IsLoading { get; private set; }

    [ObservableProperty]
    public partial string? Problem { get; private set; }

    [ObservableProperty]
    public partial string? Notice { get; protected set; }

    // Cancelled when the page leaves the stack. The source is only cancelled, never disposed,
    // so a load finishing after that can still ask.
    protected CancellationToken Closing => this.closing.Token;

    protected abstract Task LoadCoreAsync();

    [RelayCommand]
    private Task LoadAsync() => this.RunAsync(this.LoadCoreAsync, showsLoading: true);

    // A load as LoadCommand runs one - a problem shown with "Try again" - and, unless told not to,
    // the loading shown while it runs. Not shown for a page that changes what it already shows
    // (the image viewer's next picture): the strip coming and going would shake the page.
    //
    // Two at once (the first load still waiting for a slow line when the app comes back to the
    // screen and refreshes): the one started last says how it went - an older one failing late
    // put "Try again" over the list the newer one had just filled.
    protected async Task RunAsync(Func<Task> load, bool showsLoading)
    {
        int run = ++this.runs;

        if (showsLoading)
            this.IsLoading = true;

        this.Problem = null;

        try
        {
            await load();
        }
        catch (OperationCanceledException) when (this.closing.IsCancellationRequested)
        {
            // The page was closed - nobody is looking.
        }
        catch (Exception e) when (run == this.runs)
        {
            this.Problem = PageViewModel.ProblemWith(e);
        }
        catch (Exception)
        {
            // A newer load has said how it went.
        }
        finally
        {
            if (showsLoading)
                this.IsLoading = false;
        }
    }

    // A load has shown what it came for, and it is the newest shown: a problem left by a newer
    // load that failed first goes, and so does the loading still shown for an older one - the
    // first page's refresh overlapping its first load (HardwareListViewModel; code review,
    // 2026-12-15), where the list came under "Could not reach ...".
    protected void ShowedCurrent()
    {
        this.Problem = null;
        this.IsLoading = false;
    }

    public void Dispose()
    {
        this.closing.Cancel();
        this.OnClosed();
        GC.SuppressFinalize(this);
    }

    // What the page lets go of when it leaves the stack.
    protected virtual void OnClosed()
    {
    }

    // What a page says over what it shows, read from where that came from.
    protected static string? NoticeFor(ReadFrom from) => from switch
    {
        ReadFrom.SavedCopyNoConnection => PageViewModel.NoConnectionNotice,
        ReadFrom.SavedCopyServerFailing => PageViewModel.ServerFailingNotice,
        ReadFrom.SavedCopyUpdatesWaitForWifi => PageViewModel.UpdatesWaitForWifiNotice,
        _ => null,
    };

    // What went wrong, as the person using the app meets it.
    internal static string ProblemWith(Exception e) => e switch
    {
        DataTooNewException => e.Message,

        // The server is there, and said no - the connection is not what to check (2026-12-11).
        HttpRequestException { StatusCode: { } status } =>
            $"classic-repair-toolbox.dk answered with an error ({(int)status}). Try again later.",
        HttpRequestException or TaskCanceledException =>
            "Could not reach classic-repair-toolbox.dk. Check the connection, and try again.",
        System.Text.Json.JsonException or InvalidDataException =>
            $"The data from classic-repair-toolbox.dk could not be read: {e.Message}",

        // "Delete downloaded data" took a file as it was read or written - said without the
        // phone's own path (code review, 2026-12-15).
        FileNotFoundException or DirectoryNotFoundException =>
            "The data saved on this device changed while it was read. Try again.",
        _ => $"Something went wrong: {e.Message}",
    };
}
