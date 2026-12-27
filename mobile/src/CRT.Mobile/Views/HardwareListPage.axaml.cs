using Avalonia;
using Avalonia.Controls;
using CRT.Mobile.Logic;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

public partial class HardwareListPage : ContentPage
{
    public HardwareListPage()
    {
        this.InitializeComponent();
    }

    // The list pulled down is asked for again.
    protected override void OnDataContextChanged(EventArgs e)
    {
        base.OnDataContextChanged(e);
        this.Pull.Refresh = this.DataContext is HardwareListViewModel page ? page.RefreshAsync : null;
    }

    // With no navigation bar, nothing moves the title card right of an iPad's window controls but
    // the page itself (WindowControls; MainView moves the bar's row on every other page) - asked
    // again as the window changes, as the controls come and go with the iPad's window modes.
    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);

        if (change.Property == Page.SafeAreaPaddingProperty)
            this.ClearWindowControls();
    }

    protected override void OnSizeChanged(SizeChangedEventArgs e)
    {
        base.OnSizeChanged(e);
        this.ClearWindowControls();
    }

    // The card in the page's column, as the list under it (Logic/WideScreen.ColumnWidth): in the
    // middle of an iPad's wide screen. Its left edge moves right only as far as the window controls
    // need - in a column in the middle of the screen, they are left of it already. Both sit inside
    // the safe area, which an iPhone turned sideways has at its sides: the column is in the middle
    // of what that leaves, not of the page's whole width.
    private void ClearWindowControls()
    {
        double controls = WindowControls.Width?.Invoke() ?? 0;
        Thickness safe = this.AutomaticallyApplySafeAreaPadding ? this.SafeAreaPadding : default;
        double width = this.Bounds.Width - safe.Left - safe.Right;
        double side = 16 + Math.Max(0, (width - 32 - WideScreen.ColumnWidth) / 2);
        this.TitleCard.Margin = new Thickness(Math.Max(side, 16 + controls), 8, side, 0);
    }
}
