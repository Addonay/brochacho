using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Avalonia;
using Avalonia.Styling;

namespace primeagen.ViewModels;

public partial class MainWindowViewModel : ViewModelBase
{
    [ObservableProperty]
    private ViewModelBase _currentPage = default!;

    [ObservableProperty]
    private bool _isDarkTheme;

    [ObservableProperty]
    private string _themeIcon = "\uE122";

    public MainWindowViewModel()
    {
        Application.Current!.RequestedThemeVariant = ThemeVariant.Light;
        IsDarkTheme = false;
        UpdateThemeIcon();

        CurrentPage = new KmlGenerationViewModel();
    }

    [RelayCommand]
    private void ToggleTheme()
    {
        IsDarkTheme = !IsDarkTheme;
        Application.Current!.RequestedThemeVariant = IsDarkTheme ? ThemeVariant.Dark : ThemeVariant.Light;
        UpdateThemeIcon();
    }

    private void UpdateThemeIcon()
    {
        ThemeIcon = IsDarkTheme ? "\uE2B1" : "\uE122"; // \uE2B1 is Sun (switch to light), \uE122 is Moon (switch to dark)
    }

    [RelayCommand]
    private void NavigateToKmlGeneration()
    {
        if (CurrentPage is not KmlGenerationViewModel)
            CurrentPage = new KmlGenerationViewModel();
    }
}
