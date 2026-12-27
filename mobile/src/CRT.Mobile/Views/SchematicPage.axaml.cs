using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.VisualTree;
using CRT.Mobile.Logic;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

// ###########################################################################################
// The schematic over the component panel. The panel's handle drags it taller or shorter; the
// share of the page it ends at is remembered (SchematicViewModel.KeepSheetShare), and every
// schematic opens its panel at that size.
//
// TURNED SIDEWAYS, THE SCHEMATIC HAS THE WHOLE SCREEN (owner request, 2026-12-13: "when I am
// viewing a schematic image in landscape mode, then I want the header and footer to hide"): the
// navigation bar goes, and so does what is under the picture - the hint or the component panel -
// and both come back when the phone is upright again. A tap still chooses a component, its
// panel showing upright. What is over the picture stays - the traces' note, the nets traced with
// their Clear, and "Keep screen on" - and so does a problem, with its "Try again".
//
// *** SIDEWAYS, A FIFTH OF THE WIDTH WAS BLANK (owner report, 2026-12-13: "it does not utilize
// the full width"). *** Measured on an iPhone 17 Pro Max: of the screen's 956 points the picture
// had 762 - iOS's safe area kept 62 clear at each side (the Dynamic Island's and the corners'),
// and the board, 1.8 times as wide as high, fitted whole into what was left by its height. So
// sideways the picture goes edge to edge, under the safe area as a photo does, and fills the
// width (ZoomView.FillsWidth); what is over it stays inside the safe area.
// ###########################################################################################
public partial class SchematicPage : ContentPage
{
    private IPointer? dragging;
    private double dragStartY;
    private double dragStartHeight;
    private double dragShare;

    public SchematicPage()
    {
        this.InitializeComponent();

        this.Layout.SizeChanged += (_, _) => this.SizeSheet();
        this.SizeChanged += (_, e) => this.FitTo(e.NewSize);
        this.Status.SizeChanged += (_, _) => this.PlaceOverPicture();
        this.Handle.PointerPressed += this.OnHandlePressed;
        this.Handle.PointerMoved += this.OnHandleMoved;
        this.Handle.PointerReleased += this.OnHandleReleased;
        this.Handle.PointerCaptureLost += this.OnHandleCaptureLost;
    }

    private SchematicViewModel? Model => this.DataContext as SchematicViewModel;

    // "Clear" is shown in the navigation bar, outside the page, so it never inherits the page's
    // DataContext: it is handed over here.
    protected override void OnDataContextChanged(EventArgs e)
    {
        base.OnDataContextChanged(e);
        this.ClearButton.DataContext = this.DataContext;
        this.SizeSheet();
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);

        if (change.Property == Page.SafeAreaPaddingProperty)
            this.PlaceOverPicture();
    }

    // Wider than high: sideways - the window, not the page, which the bar going makes taller:
    // in a window a little taller than wide (an iPad's, the desktop preview's) the page's own
    // size turned it sideways and upright again on every layout.
    private void FitTo(Size size)
    {
        Size window = TopLevel.GetTopLevel(this)?.ClientSize ?? size;
        bool sideways = window.Width > window.Height;
        NavigationPage.SetHasNavigationBar(this, !sideways);
        this.Footer.IsVisible = !sideways;
        this.AutomaticallyApplySafeAreaPadding = !sideways;
        this.FindAncestorOfType<MainView>()?.ShareSafeArea();
        this.Picture.FillsWidth = sideways;

        // With no back arrow, the swipe from the left edge is the way back - as on every page.
        this.Picture.LeavesEdgeToSwipeBack = sideways;
        this.PlaceOverPicture();
    }

    // With the page edge to edge, what is over the picture keeps inside the safe area itself - and,
    // on an iPad, clear of its window controls, which the navigation bar's row otherwise moves past
    // (WindowControls, MainView). The window controls are at the top left only, so the "Keep screen
    // on" corner keeps clear of the home indicator and the screen's corners alone: at the bottom
    // right upright, and at the top right sideways (owner request, 2026-12-15 - it was the bottom
    // left), its note on its left both ways. Sideways, the traces' note and the traced bar over the
    // picture's top stop short of it, or the bar's Clear would be under it.
    //
    // The safe area's top (an iPad's status bar, sideways) is kept clear of once: by the page's message -
    // loading, a problem - while it shows one, the picture starting under it, and else by what is over
    // the picture. The message's margin counts with nothing to say too, and moved the picture down.
    private void PlaceOverPicture()
    {
        bool edgeToEdge = !this.AutomaticallyApplySafeAreaPadding;
        Thickness safe = edgeToEdge ? this.SafeAreaPadding : default;
        double controls = edgeToEdge ? WindowControls.Width?.Invoke() ?? 0 : 0;
        double corner = edgeToEdge ? this.KeepScreenOnButton.Width + 8 : 0;
        bool saysSomething = this.Status.Bounds.Height > 0;
        double top = saysSomething ? 0 : safe.Top;
        this.Status.Margin = new Thickness(safe.Left + controls, saysSomething ? safe.Top : 0, safe.Right, 0);
        this.OverPicture.Margin = new Thickness(8 + safe.Left + controls, 8 + top, 8 + safe.Right + corner, 8);
        this.ScreenCorner.Margin = new Thickness(8 + safe.Left, 8 + top, 8 + safe.Right, 8 + safe.Bottom);
        this.ScreenCorner.VerticalAlignment = edgeToEdge ? VerticalAlignment.Top : VerticalAlignment.Bottom;
    }

    private void SizeSheet()
    {
        if (this.Model is { } model)
            this.SetSheetShare(model.SheetShare);
    }

    private void SetSheetShare(double share)
    {
        if (this.Layout.Bounds.Height > 0)
            this.Sheet.Height = share * this.Layout.Bounds.Height;
    }

    private void OnHandlePressed(object? sender, PointerPressedEventArgs e)
    {
        if (this.Model is not { } model)
            return;

        // The page's swipe-back would take a finger that strays sideways (ZoomImage has the story).
        e.PreventGestureRecognition();
        e.Handled = true;

        // *** A SECOND FINGER MID-DRAG TOOK THE DRAG OVER (found 2026-12-14, SchematicPageTests). ***
        // It started from the size last remembered, so the panel jumped back to where the drag
        // began. The first finger keeps it: it holds the handle's capture, so losing it is heard.
        if (this.dragging is not null)
            return;

        e.Pointer.Capture(this.Handle);
        this.dragging = e.Pointer;
        this.dragStartY = e.GetPosition(this.Layout).Y;
        this.dragShare = model.SheetShare;
        this.dragStartHeight = this.dragShare * this.Layout.Bounds.Height;
    }

    private void OnHandleMoved(object? sender, PointerEventArgs e)
    {
        if (e.Pointer != this.dragging)
            return;

        double height = this.dragStartHeight - (e.GetPosition(this.Layout).Y - this.dragStartY);
        this.dragShare = SheetSize.ShareOf(height, this.Layout.Bounds.Height);
        this.SetSheetShare(this.dragShare);
        e.Handled = true;
    }

    private void OnHandleReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (e.Pointer != this.dragging)
            return;

        this.dragging = null;
        e.Pointer.Capture(null);
        e.Handled = true;
        this.Model?.KeepSheetShare(this.dragShare);
    }

    // The finger taken away mid-drag - the system cancelled the touch (Notification Center, a
    // call): the panel stays where it was dragged, so that is the size remembered, or the next
    // schematic would open it at the old one. A finger lifting has ended its drag already.
    private void OnHandleCaptureLost(object? sender, PointerCaptureLostEventArgs e)
    {
        if (e.Pointer != this.dragging)
            return;

        this.dragging = null;
        this.Model?.KeepSheetShare(this.dragShare);
    }
}
