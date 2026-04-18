using AutoThemeSwitcher.Services;
using Hardcodet.Wpf.TaskbarNotification;
using System;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;

namespace AutoThemeSwitcher
{
    public partial class MainWindow : FluentWindow
    {
        #region Fields

        private const int TimerIntervalSeconds = 60;

        private readonly DispatcherTimer _timer;
        private readonly LocationService _locationService = new();
        private readonly ReadingModeService _readingModeService = new();
        private SunCalculator.SunTimes _sunTimes;
        private bool _isClosing;
        private bool _isThemeChanging;
        private bool _isAutomationEnabled;
        private bool _isRefreshing;

        // Pre-allocated brushes
        private static readonly SolidColorBrush DarkBrush = new(Color.FromRgb(0x1F, 0x29, 0x37));
        private static readonly SolidColorBrush LightBrush = new(Color.FromRgb(0xFB, 0xBF, 0x24));

        #endregion

        #region Win32

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int nIndex);

        #endregion

        public MainWindow()
        {
            InitializeComponent();
            PositionNearTaskbar();

            _timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(TimerIntervalSeconds) };
            _timer.Tick += Timer_Tick;

            _isAutomationEnabled = ThemeManager.LoadAutomationEnabled();
            AutomationToggleSwitch.IsChecked = _isAutomationEnabled;

            StartupToggleSwitch.IsChecked = ThemeManager.IsStartupEnabled();

            _ = InitializeThemeAutomationAsync();

            // Keep tray menu check in sync
            _readingModeService.StateChanged += (s, isActive) =>
            {
                Dispatcher.Invoke(() => TrayReadingModeItem.IsChecked = isActive);
            };
        }

        #region Initialization

        private void PositionNearTaskbar()
        {
            try
            {
                // Get primary screen working area
                var screenWidth = SystemParameters.PrimaryScreenWidth;
                var screenHeight = SystemParameters.PrimaryScreenHeight;
                var workArea = SystemParameters.WorkArea;

                Left = screenWidth - Width - 20;
                Top = screenHeight - Height - (screenHeight - workArea.Bottom) - 20;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Window positioning failed: {ex.Message}");
            }
        }

        #endregion

        #region Core Logic

        private async Task InitializeThemeAutomationAsync()
        {
            try
            {
                await _locationService.RefreshAsync();
                UpdateSunTimes();
                UpdateUI();
                ApplyThemeIfNeeded();
                _timer.Start();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Theme automation init failed: {ex.Message}");
                LocationTextBlock.Text = "Location unavailable";
                _sunTimes = SunCalculator.GetFallback(DateTime.Today);
            }
        }

        private void UpdateSunTimes()
        {
            if (_locationService.HasLocation)
            {
                _sunTimes = SunCalculator.Calculate(
                    DateTime.Today,
                    _locationService.Latitude!.Value,
                    _locationService.Longitude!.Value);
            }

            if (!_sunTimes.IsValid)
                _sunTimes = SunCalculator.GetFallback(DateTime.Today);
        }

        private void ApplyThemeIfNeeded()
        {
            try
            {
                var now = DateTime.Now;
                bool shouldBeDark = _sunTimes.IsDark(now);
                bool isDark = ThemeManager.IsDarkMode();

                if (shouldBeDark != isDark)
                {
                    ThemeManager.SetTheme(shouldBeDark);
                    Dispatcher.Invoke(() =>
                    {
                        ApplyWpfUiTheme(shouldBeDark);
                        ShowNotification($"Switched to {(shouldBeDark ? "Dark" : "Light")} theme");
                    });
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Theme apply failed: {ex.Message}");
            }
        }

        private void ToggleTheme()
        {
            if (_isThemeChanging) return;
            _isThemeChanging = true;
            try
            {
                bool isDark = ThemeManager.IsDarkMode();
                ThemeManager.SetTheme(!isDark);
                Dispatcher.Invoke(() =>
                {
                    ApplyWpfUiTheme(!isDark);
                    UpdateUI();
                });
            }
            finally
            {
                _isThemeChanging = false;
            }
        }

        private void ToggleReadingMode()
        {
            _readingModeService.Toggle();

            Dispatcher.Invoke(() =>
            {
                ReadingModeToggleSwitch.IsChecked = _readingModeService.IsActive;
                ReadingIntensitySlider.IsEnabled = _readingModeService.IsActive;
            });

            ShowNotification(_readingModeService.IsActive ? "Reading mode ON" : "Reading mode OFF");
        }

        /// <summary>
        /// Sync WPF-UI theme with the system dark/light state.
        /// </summary>
        private static void ApplyWpfUiTheme(bool dark)
        {
            ApplicationThemeManager.Apply(
                dark ? ApplicationTheme.Dark : ApplicationTheme.Light,
                WindowBackdropType.Mica,
                true);
        }

        #endregion

        #region UI Updates

        private void UpdateUI()
        {
            try
            {
                var now = DateTime.Now;

                string greeting = now.Hour switch
                {
                    >= 5 and < 12 => "🌅 Good morning!",
                    >= 12 and < 17 => "☀️ Good afternoon!",
                    >= 17 and < 22 => "🌇 Good evening!",
                    _ => "🌙 Good night!"
                };

                LocationTextBlock.Text = _locationService.HasLocation
                    ? $"{greeting} — {_locationService.DisplayName}"
                    : greeting;

                SunriseTextBlock.Text = $"{_sunTimes.Sunrise:t}";
                SunsetTextBlock.Text = $"{_sunTimes.Sunset:t}";

                var nextSwitch = _sunTimes.GetNextSwitch(now);
                NextSwitchTextBlock.Text = $"{nextSwitch:t}";

                bool isDark = _sunTimes.IsDark(now);
                ThemeStatusTextBlock.Text = isDark ? "Dark Mode" : "Light Mode";
                ThemeIndicator.Fill = isDark ? DarkBrush : LightBrush;
                ThemeIcon.Text = isDark ? "🌙" : "☀️";
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"UI update failed: {ex.Message}");
            }
        }

        private void UpdateProgressRing()
        {
            try
            {
                var now = DateTime.Now;
                var nextSwitch = _sunTimes.GetNextSwitch(now);
                var lastSwitch = _sunTimes.GetLastSwitch(now);

                double totalMin = (nextSwitch - lastSwitch).TotalMinutes;
                double elapsedMin = (now - lastSwitch).TotalMinutes;

                if (totalMin <= 0) return;

                SwitchProgressRing.Value = Math.Clamp(elapsedMin / totalMin * 100, 0, 100);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Progress ring update failed: {ex.Message}");
            }
        }

        #endregion

        #region Event Handlers

        private async void Timer_Tick(object? sender, EventArgs e)
        {
            if (!_isAutomationEnabled) return;

            if (_locationService.IsStale)
                await _locationService.RefreshAsync();

            if (DateTime.Today != _sunTimes.Sunrise.Date)
                UpdateSunTimes();

            UpdateUI();
            ApplyThemeIfNeeded();
            UpdateProgressRing();
        }

        private void AutomationToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            if (AutomationToggleSwitch == null) return;
            _isAutomationEnabled = AutomationToggleSwitch.IsChecked == true;
            ThemeManager.SaveAutomationEnabled(_isAutomationEnabled);

            if (_isAutomationEnabled)
            {
                _timer.Start();
                UpdateUI();
                ApplyThemeIfNeeded();
                ShowNotification("Theme automation enabled");
            }
            else
            {
                _timer.Stop();
                ShowNotification("Theme automation disabled");
            }
        }

        private void StartupToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            if (StartupToggleSwitch == null) return;
            bool enable = StartupToggleSwitch.IsChecked == true;
            ThemeManager.SetStartupEnabled(enable);
            ShowNotification(enable ? "Application will run on startup" : "Removed from startup");
        }

        private void ReadingModeToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            if (ReadingModeToggleSwitch == null) return;
            if (ReadingModeToggleSwitch.IsChecked == true)
            {
                _readingModeService.Activate();
                ReadingIntensitySlider.IsEnabled = true;
                ShowNotification("Reading mode enabled");
            }
            else
            {
                _readingModeService.Deactivate();
                ReadingIntensitySlider.IsEnabled = false;
                ShowNotification("Reading mode disabled");
            }
        }

        private void ReadingIntensitySlider_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (!_readingModeService.IsActive || ReadingIntensitySlider == null) return;
            _readingModeService.UpdateIntensity(
                sepia: ReadingIntensitySlider.Value,
                texture: ReadingIntensitySlider.Value * 0.34);
        }

        private async void RefreshLocationButton_Click(object sender, RoutedEventArgs e)
            => await RefreshLocationAndTimesAsync();

        private async Task RefreshLocationAndTimesAsync()
        {
            if (_isRefreshing) return;
            _isRefreshing = true;

            LocationTextBlock.Text = "Refreshing location...";
            try
            {
                await _locationService.RefreshAsync();
                UpdateSunTimes();
                UpdateUI();
                ShowNotification("Location updated successfully");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Location refresh failed: {ex.Message}");
                LocationTextBlock.Text = "Location unavailable";
                ShowNotification("Failed to refresh location");
            }
            finally
            {
                _isRefreshing = false;
            }
        }

        #endregion

        #region Window Controls

        private void MinimizeButton_Click(object sender, RoutedEventArgs e) => Hide();

        private void CloseButton_Click(object sender, RoutedEventArgs e) => QuitApplication();
        private void QuitButton_Click(object sender, RoutedEventArgs e) => QuitApplication();

        protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            if (!_isClosing)
            {
                e.Cancel = true;
                Hide();
                ShowNotification("Minimized to system tray");
            }
            base.OnClosing(e);
        }

        private void QuitApplication()
        {
            _isClosing = true;
            _timer.Stop();
            _readingModeService.Dispose();
            TrayIcon.Dispose();
            Application.Current.Shutdown();
        }

        private void ShowWindow()
        {
            Show();
            WindowState = WindowState.Normal;
            Activate();
            SetForegroundWindow(new System.Windows.Interop.WindowInteropHelper(this).Handle);
        }

        private void ShowNotification(string message)
        {
            TrayIcon.ShowBalloonTip("Auto Theme Switcher", message, BalloonIcon.Info);
        }

        #endregion

        #region Tray Menu

        private void TrayIcon_LeftClick(object sender, RoutedEventArgs e) => ShowWindow();
        private void TrayIcon_DoubleClick(object sender, RoutedEventArgs e) => ToggleTheme();

        private void TrayMenu_Open(object sender, RoutedEventArgs e) => ShowWindow();
        private void TrayMenu_ToggleTheme(object sender, RoutedEventArgs e) => ToggleTheme();
        private void TrayMenu_ToggleReadingMode(object sender, RoutedEventArgs e) => ToggleReadingMode();
        private void TrayMenu_RefreshLocation(object sender, RoutedEventArgs e) => _ = RefreshLocationAndTimesAsync();
        private void TrayMenu_Exit(object sender, RoutedEventArgs e) => QuitApplication();

        #endregion

        #region Keyboard Shortcuts

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);

            if (Keyboard.Modifiers != ModifierKeys.Control) return;

            switch (e.Key)
            {
                case Key.T:
                    e.Handled = true;
                    ToggleTheme();
                    break;
                case Key.R:
                    e.Handled = true;
                    _ = RefreshLocationAndTimesAsync();
                    break;
                case Key.E:
                    e.Handled = true;
                    ToggleReadingMode();
                    break;
            }
        }

        #endregion
    }
}
