using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Platform;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Templates;
using Avalonia.Input;
using Avalonia.Input.GestureRecognizers;
using Avalonia.Layout;
using Avalonia.Markup.Xaml.MarkupExtensions;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using Avalonia.Styling;
using Avalonia.VisualTree;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

// ###########################################################################################
// THE APP'S NAVIGATION STACK: hardware, then board, then schematic, each page pushed on the
// last. The back arrow, a tap anywhere on the bar at the top, and a swipe to the right go back
// - the swipe on every page but the image viewer, where a sideways swipe changes picture. A
// page popped off is disposed, so it stops loading and lets go of its pictures.
//
// It also puts on what Settings chose: the theme - on the window, not the Application, so a
// test's window never changes the theme of another test's - and what a tap gives, as a style
// on every button and schematic in it (Logic/TapFeedback).
// ###########################################################################################
public sealed class MainView : NavigationPage, INavigator
{
    // A page's title in the bar (every page's Header is its view model), and over it, smaller,
    // the board it is on (PageViewModel.Subtitle - owner request, 2026-12-11: "two lines (board
    // should be smaller text)"; on top, as it "comes prior to the other information"); the title
    // a little smaller then, so both fit the bar (the classes, Themes/Styles.axaml). Each line is
    // made smaller until it fits the bar's width -
    // never larger, and never cut off: the image viewer's title is the component's whole name
    // ("U32 | Phase detector | 4044"), and the shipped boards' longest, 47 characters, ran past
    // the edge of a 375-point iPhone at the bar's size. The dividers in the normal weight
    // (DividedTitle). Set once, not bound: a page's titles never change, and the template is
    // built anew for each page (no recycling).
    private static readonly FuncDataTemplate<PageViewModel> PageTitle = new((page, _) =>
    {
        var title = new TextBlock();
        DividedTitle.Fill(title, page.Title);
        var lines = new StackPanel { VerticalAlignment = VerticalAlignment.Center };

        if (page.Subtitle is { Length: > 0 } board)
        {
            title.Classes.Add("underSubtitle");
            var over = new TextBlock { Classes = { "subtitle" } };
            DividedTitle.Fill(over, board);
            lines.Children.Add(MainView.Fitted(over));
        }

        lines.Children.Add(MainView.Fitted(title));
        return lines;
    }, supportsRecycling: false);

    private readonly DataClient data;
    private readonly PhoneSettings settings;
    private readonly FeedbackSender feedback;
    private readonly UsageReporter usage;
    private Decorator? bar;
    private IInsetsManager? insets;

    // The hardware list, the page every other is opened from.
    private HardwareListViewModel? firstPage;

    public MainView(DataClient data, PhoneSettings settings, FeedbackSender feedback, UsageReporter usage)
    {
        this.data = data;
        this.settings = settings;
        this.feedback = feedback;
        this.usage = usage;
        this.Popped += (_, e) => (e.Page?.DataContext as IDisposable)?.Dispose();
        this.Styles.Add(new Style(x => x.Is<Page>()) { Setters = { new Setter(Page.HeaderTemplateProperty, MainView.PageTitle) } });
        this.ActualThemeVariantChanged += (_, _) => this.TellGround();
        TapFeedback.FollowButtonsIn(this);

        // "tappable": any other control a tap does something on, which calls TapFeedback.Give itself.
        // A list pulled far enough to refresh (PullToRefresh) ticks as an iPhone's does: the
        // vibration alone, never the click.
        this.Styles.Add(TapFeedback.StyleOf(x => Selectors.Or(x.Is<Button>(), x.Is<ZoomImage>(), x.Class("tappable")), "TapGives"));
        this.Styles.Add(TapFeedback.StyleOf(x => x.Is<PullToRefresh>(), "VibrationAlone"));

        // Text held down vibrates by itself, whatever Settings said (code review, 2026-12-31). No tap, so
        // it is Avalonia's to give on Android too.
        this.Styles.Add(new Style(x => x.Is<TextBox>()) { Setters = { new Setter(PlatformFeedback.FeedbackTypeProperty, new DynamicResourceExtension("VibrationAlone")) } });
        this.ApplySettings();
    }

    // ###########################################################################################
    // BACK ON THE SCREEN after the phone kept the app in the background (App, from Avalonia's
    // IActivatableLifetime - iOS's "will enter foreground"): the hardware list is asked for again
    // (HardwareListViewModel.RefreshAsync), wherever in the app the person is - it is under every
    // page, and what they come back to there is current. A board's own pages ask for its file as
    // each is opened. "Keep screen on" is said to the phone again: iOS's own screens (a video in
    // AVKit) set the Auto-Lock back as they close (code review, 2026-12-15). And the usage
    // statistics, which rest while the app is off the screen, go on.
    // ###########################################################################################
    public Task ReturnedToScreenAsync()
    {
        this.usage.Start();
        this.ApplyKeepScreenOn(again: true);
        return this.firstPage?.RefreshAsync() ?? Task.CompletedTask;
    }

    // Into the background: nothing is counted there (UsageReporter.Stop), and iOS may have drawn the
    // start screen's pictures anew since the start (LaunchScreen).
    public void LeftScreen()
    {
        this.usage.Stop();
        LaunchScreen.Follow(this.settings.Theme);
    }

    public async Task OpenFileAsync(string path, string title)
    {
        if (PlatformOpener.Current is { } platform)
            await platform.OpenFileAsync(path, title);
        else if (TopLevel.GetTopLevel(this)?.Launcher is { } launcher)
            await launcher.LaunchFileInfoAsync(new FileInfo(path));
    }

    public async Task OpenLinkAsync(Uri link)
    {
        if (PlatformOpener.Current is { } platform)
            await platform.OpenLinkAsync(link);
        else if (TopLevel.GetTopLevel(this)?.Launcher is { } launcher)
            await launcher.LaunchUriAsync(link);
    }

    // ###########################################################################################
    // A question over the whole screen (AlertPopup), the navigation bar and the status bar dimmed
    // too: on the window's overlay layer, where popups go, as big as the window for as long as it
    // is open - turned sideways too. It fades in and out as the pages slide, so not where the
    // pages do not (the tests). One at a time: asked again while open, the answer is no.
    // ###########################################################################################
    public async Task<bool> ConfirmAsync(string title, string message, string action)
    {
        if (OverlayLayer.GetOverlayLayer(this) is not { } layer || layer.Children.OfType<AlertPopup>().Any())
            return false;

        var alert = new AlertPopup(title, message, action);
        this.asked = alert;
        alert.GiveFeedback(TapFeedback.TypeOf(this.settings.TapSound, this.settings.TapVibration));
        bool fade = this.ModalTransition is not null;

        void Fit()
        {
            alert.Width = layer.Bounds.Width;
            alert.Height = layer.Bounds.Height;
        }

        void Resized(object? sender, SizeChangedEventArgs e) => Fit();

        Fit();
        layer.SizeChanged += Resized;
        layer.Children.Add(alert);
        alert.Show(fade);

        try
        {
            return await alert.Answered;
        }
        finally
        {
            this.asked = null;
            await alert.HideAsync(fade);
            layer.SizeChanged -= Resized;
            layer.Children.Remove(alert);
        }
    }

    // Android's back button and back gesture: a question open is answered Cancel, and the page under
    // it stays; otherwise the page goes back, as the arrow does (NavigationPage's own).
    protected override bool OnSystemBackButtonPressed()
    {
        if (this.OpenQuestion is not { } question)
            return base.OnSystemBackButtonPressed();

        question.Cancel();
        return true;
    }

    // The question not yet answered: it lies on the screen's own layer, so it goes with the screen
    // (OnDetachedFromVisualTree).
    private AlertPopup? asked;

    // The question asked now (ConfirmAsync), null for none.
    internal AlertPopup? OpenQuestion => OverlayLayer.GetOverlayLayer(this)?.Children.OfType<AlertPopup>().FirstOrDefault();

    public void ApplySettings()
    {
        this.ApplyTheme();
        LaunchScreen.Follow(this.settings.Theme);
        this.Resources["TapGives"] = TapFeedback.TypeOf(this.settings.TapSound, this.settings.TapVibration);
        this.Resources["VibrationAlone"] = TapFeedback.TypeOf(sound: false, this.settings.TapVibration);

        // Usage statistics turned off: what still waits to be sent goes.
        this.usage.Apply();
        this.ApplyKeepScreenOn();
    }

    // Again when the phone itself turns light or dark, where the platform tells of it (PhoneTheme).
    private void ApplyTheme()
    {
        if (TopLevel.GetTopLevel(this) is { } window)
            window.RequestedThemeVariant = AppTheme.VariantOf(this.settings.Theme, PhoneTheme.IsDark());
    }

    // ###########################################################################################
    // "KEEP SCREEN ON" (owner request, 2026-12-15: so the screen does not "power off ... so
    // quickly" while a schematic is read at the bench): with the toggle over the schematic on, the
    // phone's Auto-Lock waits while a schematic is on the screen, or a picture opened from its
    // component panel - a pinout or a baseline is read beside it. Back on the board, or anywhere
    // else in the app, the phone locks as it is set to.
    // ###########################################################################################
    internal bool KeepsScreenOn { get; private set; }

    public void ApplyKeepScreenOn() => this.ApplyKeepScreenOn(again: false);

    // `again`: said to the phone even when it did not change.
    private void ApplyKeepScreenOn(bool again)
    {
        bool on = this.settings.KeepScreenOn && this.CurrentPage is SchematicPage or ImageViewerPage;

        if (on == this.KeepsScreenOn && !again)
            return;

        this.KeepsScreenOn = on;
        AutoLock.Pause(on);
    }

    public async Task OpenAsync(PageViewModel page)
    {
        Page view = MainView.PageFor(page);
        await this.PushAsync(view);

        // PushAsync does nothing while another page is still sliding in (a double tap).
        if (this.CurrentPage != view)
        {
            page.Dispose();
            return;
        }

        await page.LoadCommand.ExecuteAsync(null);
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);

        // On the image viewer a sideways swipe goes to the picture before or after; on every other
        // page, one to the right goes back.
        //
        // *** IsGestureEnabled ALONE LEFT THE IMAGE VIEWER'S BAR DEAF TO SWIPES (2026-12-11). ***
        // It only stops the swipe going back: the swipe-back's recogniser still took every finger
        // that moved sideways, and a finger a recogniser takes is never heard lifting by anything
        // else - so on the iPhone a swipe on the bar did nothing. Off, the recogniser takes none.
        if (change.Property == Page.CurrentPageProperty)
        {
            bool swipesBack = this.CurrentPage is not ImageViewerPage;
            this.IsGestureEnabled = swipesBack;

            foreach (SwipeGestureRecognizer swipeBack in this.GestureRecognizers.OfType<SwipeGestureRecognizer>())
                swipeBack.IsEnabled = swipesBack;

            this.ApplyKeepScreenOn();
        }
    }

    // The whole bar at the top goes back, not only its arrow (owner request, 2026-12-11): a tap on
    // the page's title, or beside it, does what the arrow does. A button in the bar - the arrow
    // itself, "Clear" - does its own.
    protected override void OnApplyTemplate(TemplateAppliedEventArgs e)
    {
        base.OnApplyTemplate(e);

        this.bar = e.NameScope.Find<Decorator>("PART_NavigationBar");
        this.ClearWindowControls();

        if (this.bar is not { } bar || e.NameScope.Find<Button>("PART_BackButton") is not { } back)
            return;

        bar.Tapped += (_, tapped) =>
        {
            bool onButton = (tapped.Source as Visual)?.GetSelfAndVisualAncestors().TakeWhile(v => v != bar).OfType<Button>().Any() ?? false;

            if (onButton || !back.IsEffectivelyVisible || !this.CanGoBack)
                return;

            tapped.Handled = true;
            TapFeedback.Give(back);
            _ = this.PopAsync();
        };
    }

    // The iPad's window controls come and go with its window modes. A change of mode changes the
    // window's size - or, for an iPhone app on an iPad, drawn at an iPhone's size whatever the
    // mode, only its safe area, which the controls' row is part of (code review, 2026-12-13).
    protected override void OnSizeChanged(SizeChangedEventArgs e)
    {
        base.OnSizeChanged(e);
        this.FitToScreen();
    }

    private void OnSafeAreaChanged(object? sender, SafeAreaChangedArgs e) => this.FitToScreen();

    // *** A PAGE WHOSE BAR COMES OR GOES ASKS FOR ITS SAFE AREA AGAIN (found 2026-12-18 on an iPad
    // turned sideways). *** The bar keeps the safe area's top to itself, and Avalonia 12.2.1's
    // NavigationPage shares the safe area out anew only when it changes or another page comes, not
    // when the page shows or hides its bar. An iPad's is the same upright and sideways, so the
    // schematic sideways, without a bar, had "Keep screen on" over the status bar's battery.
    public void ShareSafeArea() => this.UpdateContentSafeAreaPadding();

    // Every page below the status bar (StatusBar) and the bars' rows right of the window controls.
    private void FitToScreen()
    {
        StatusBar.KeepBelow?.Invoke();
        this.ClearWindowControls();
    }

    // The phone's window in the theme's own ground (WindowGround) - once the app is on a screen, as the
    // theme is the window's.
    private void TellGround()
    {
        if (TopLevel.GetTopLevel(this) is not null && this.TryFindResource("Bg", this.ActualThemeVariant, out object? found) && found is ISolidColorBrush ground)
            WindowGround.Follow(ground.Color);
    }

    // The top bar's back arrow, title and buttons right of the iPad's window controls
    // (WindowControls); the bar's background still reaches the edge.
    //
    // *** THE BAR'S ROW, NOT THE BAR (2026-12-13). *** The bar's padding is Avalonia's: on iOS it
    // sets it to the safe area - the status bar's height above the row - and its own setting
    // replaced this one, so the iPad's controls stayed over the arrow. The row's margin is the
    // app's (NavigationPageTopBarMargin), here with the controls' room added at its left.
    private void ClearWindowControls()
    {
        double controls = WindowControls.Width?.Invoke() ?? 0;

        if (this.bar?.Child is Layoutable row && this.TryFindResource("NavigationPageTopBarMargin", out object? found) && found is Thickness margin)
            row.Margin = new Thickness(margin.Left + controls, margin.Top, margin.Right, margin.Bottom);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnDetachedFromVisualTree(e);

        if (this.insets is not null)
            this.insets.SafeAreaChanged -= this.OnSafeAreaChanged;

        this.insets = null;
        PhoneTheme.Turned -= this.ApplyTheme;
        this.usage.Stop();

        // *** A QUESTION OPEN WENT WITH THE SCREEN, AND "DELETE DOWNLOADED DATA" STAYED DISABLED (code
        // review, 2026-12-29). *** Android throws a screen away while the app runs on; nobody could
        // answer the question then, and its row waited for the answer. No answer is Cancel.
        this.asked?.Cancel();
    }

    protected override async void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        PhoneTheme.Turned += this.ApplyTheme;
        this.ApplySettings();
        this.TellGround();
        this.usage.Start();

        this.insets = TopLevel.GetTopLevel(this)?.InsetsManager;

        if (this.insets is not null)
            this.insets.SafeAreaChanged += this.OnSafeAreaChanged;

        if (this.CurrentPage is null)
        {
            var hardware = new HardwareListViewModel(this.data, this, this.settings, this.feedback, this.usage);
            this.firstPage = hardware;
            await this.OpenAsync(hardware);
#if DEBUG
            await StartShortcut.OpenAsync(hardware, this);
#endif
        }
    }

    private static Page PageFor(PageViewModel page) => page switch
    {
        HardwareListViewModel => new HardwareListPage { DataContext = page },
        BoardListViewModel => new BoardListPage { DataContext = page },
        BoardViewModel => new BoardPage { DataContext = page },
        SchematicViewModel => new SchematicPage { DataContext = page },
        ImageViewerViewModel => new ImageViewerPage { DataContext = page },
        SettingsViewModel => new SettingsPage { DataContext = page },
        AboutViewModel => new AboutPage { DataContext = page },
        LicenceViewModel => new LicencePage { DataContext = page },
        FeedbackViewModel => new FeedbackPage { DataContext = page },
        _ => throw new ArgumentException($"No page shows a {page.GetType().Name}.", nameof(page)),
    };

    // A line of the title made smaller until it fits the bar's width, never larger.
    private static Viewbox Fitted(Control line) => new()
    {
        StretchDirection = StretchDirection.DownOnly,
        HorizontalAlignment = HorizontalAlignment.Left,
        Child = line,
    };
}
