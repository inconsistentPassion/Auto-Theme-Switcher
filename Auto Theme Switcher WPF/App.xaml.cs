using System.Windows;
using Wpf.Ui.Appearance;

namespace AutoThemeSwitcher
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            // Initialize WPF-UI theme system — follows system light/dark
            ApplicationThemeManager.Apply(
                Theme.GetAppTheme() == ApplicationTheme.Dark
                    ? ApplicationTheme.Dark
                    : ApplicationTheme.Light,
                WindowBackdropType.Mica,
                true);
        }
    }
}
