using Avalonia.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CRT.Mobile.ViewModels;

// One of a few choices, the chosen one marked: the component panel's regions (filled with the
// region's colours when chosen - Fill and Ink), the Settings page's themes (a tick).
public sealed partial class Choice(string name, Action<string> choose) : ObservableObject
{
    public string Name { get; } = name;

    public IBrush? Fill { get; init; }

    public IBrush? Ink { get; init; }

    [ObservableProperty]
    public partial bool IsChosen { get; set; }

    [RelayCommand]
    private void Choose() => choose(this.Name);
}
