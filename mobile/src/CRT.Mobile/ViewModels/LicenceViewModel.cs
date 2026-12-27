using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Logic;

namespace CRT.Mobile.ViewModels;

// ONE LICENCE'S TEXT, opened from the About page's Licences: what it covers as the title, and the
// text paragraph by paragraph (Licences.Paragraphs) - SkiaSharp's notices alone are some 460.
public sealed class LicenceViewModel(Licence licence) : PageViewModel
{
    public override string Title => licence.Name;

    public IReadOnlyList<string> Paragraphs { get; } = Licences.Paragraphs(licence.Text);

    protected override Task LoadCoreAsync() => Task.CompletedTask;
}

// A licence's row on the About page: what it covers, which licence, and its text a tap away.
public sealed partial class LicenceItem(Licence licence, INavigator navigator)
{
    public string Name => licence.Name;

    public string Kind => licence.Kind;

    [RelayCommand]
    private Task Open() => navigator.OpenAsync(new LicenceViewModel(licence));
}
