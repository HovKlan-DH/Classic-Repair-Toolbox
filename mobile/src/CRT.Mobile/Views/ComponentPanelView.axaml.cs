using Avalonia;
using Avalonia.Controls;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

public partial class ComponentPanelView : UserControl
{
    // One tile of the strip and the space after it, in points (ComponentPanelView.axaml).
    internal const double TileStride = 108 + 8;

    public ComponentPanelView()
    {
        this.InitializeComponent();
        this.BaselinesLink.Click += (_, _) => this.ScrollToPins();
        this.Strip.ScrollChanged += (_, _) => this.WantVisibleThumbnails();
    }

    // How many of the strip's thumbnails to have loaded: those it shows, and a screen more, so
    // the next are there before they are scrolled to.
    internal static int ThumbnailsFor(double offset, double viewport) =>
        (int)Math.Ceiling((offset + (2 * viewport)) / ComponentPanelView.TileStride);

    // Another component: its panel starts at its title, and its strip at its first picture, not
    // where the last one's were scrolled to.
    protected override void OnDataContextChanged(EventArgs e)
    {
        base.OnDataContextChanged(e);
        this.Scroller.Offset = default(Vector);
        this.Strip.Offset = default(Vector);
        this.WantVisibleThumbnails();
    }

    private void WantVisibleThumbnails()
    {
        if (this.DataContext is ComponentPanel panel && this.Strip.Viewport.Width > 0)
            panel.WantThumbnails(ComponentPanelView.ThumbnailsFor(this.Strip.Offset.X, this.Strip.Viewport.Width));
    }

    // The pins' heading to the top of the panel - or as near as the panel scrolls.
    internal void ScrollToPins()
    {
        if (this.PinsSection.TranslatePoint(default, this.Scroller.Content as Visual ?? this.Scroller) is { } top)
            this.Scroller.Offset = new Vector(0, top.Y);
    }
}
