using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Handlers.DataHandling;

namespace CRT
{
    // What was answered in CapturesWaitingWindow - closed from its title bar, ShowDialog returns null, taken as Cancel.
    internal enum CapturesWaitingChoice
    {
        Cancel,
        ThrowAway,
        Set,
    }

    // ###########################################################################################
    // Asked as "Capture from oscilloscope pin-by-pin" - or the virtual oscilloscope opened by itself - is closed by hand while captures
    // wait to be set as their pins' baselines (owner request, 2026-12-10; asked, "set them all, throw them away, or cancel";
    // BaselineCaptureWindow.Waiting.cs): each set as it waits, all thrown away, or the window stays.
    //
    // Enter and Escape both CANCEL, on the Tunnel route - "Throw them away" cannot be taken back, and a focused button takes Enter on the
    // bubbling route, so a reflexive key never throws captures away (DiscardDraftWindow's rule).
    // ###########################################################################################
    public partial class CapturesWaitingWindow : Window
    {
        public CapturesWaitingWindow()
        {
            this.InitializeComponent();
            this.AddHandler(KeyDownEvent, this.OnWindowPreviewKeyDown, RoutingStrategies.Tunnel);
        }

        // Said of `count` captures waiting.
        internal void Initialize(int count)
        {
            this.Title = ComponentPaneWording.CapturesWaitingTitle;
            this.HeadingText.Text = ComponentPaneWording.CapturesWaitingTitle;
            this.QuestionText.Text = ComponentPaneWording.CapturesWaitingQuestion(count);
            this.DetailText.Text = ComponentPaneWording.CapturesWaitingDetail(count);
            this.SetButton.Content = ComponentPaneWording.CapturesWaitingSet(count);
            this.ThrowAwayButton.Content = ComponentPaneWording.CapturesWaitingThrowAway(count);
        }

        private void OnWindowPreviewKeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Key is Key.Escape or Key.Enter)
            {
                this.Close(CapturesWaitingChoice.Cancel);
                e.Handled = true;
            }
        }

        private void OnCancelClick(object? sender, RoutedEventArgs e) => this.Close(CapturesWaitingChoice.Cancel);

        private void OnThrowAwayClick(object? sender, RoutedEventArgs e) => this.Close(CapturesWaitingChoice.ThrowAway);

        private void OnSetClick(object? sender, RoutedEventArgs e) => this.Close(CapturesWaitingChoice.Set);
    }
}
