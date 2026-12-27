using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.VisualTree;
using CRT.Mobile.Logic;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Views;

public partial class AboutPage : ContentPage
{
    public AboutPage()
    {
        this.InitializeComponent();

        // A tap on a changelog line with a link opens it - the line is the link's tap target, as a
        // finger is too broad for the words alone.
        this.ChangelogList.Tapped += (_, tapped) =>
        {
            ChangelogLine? line = (tapped.Source as Visual)?.GetSelfAndVisualAncestors()
                .OfType<Control>().Select(control => control.DataContext).OfType<ChangelogLine>().FirstOrDefault();

            if (line?.Url is null || this.DataContext is not AboutViewModel about)
                return;

            tapped.Handled = true;
            this.ChangelogList.PerformFeedback(FeedbackAction.Click);
            about.OpenChangelogLinkCommand.Execute(line);
        };
    }
}
