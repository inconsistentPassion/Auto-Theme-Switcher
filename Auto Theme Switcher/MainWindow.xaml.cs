using AutoThemeSwitcher.Services;
using Microsoft.UI;
using Microsoft.UI.Composition.SystemBackdrops;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using Windows.UI.ViewManagement;
using WinRT;

namespace AutoThemeSwitcher
{
    public sealed partial class MainWindow : Window
    {
        #region Fields

        private const IconShowOptions ShowIconAndSystemMenu = IconShowOptions.ShowIconAndSystemMenu;
        private const int TimerIntervalSeconds = 60;

        private WindowsSystemDispatcherQueueHelper? _wsdqHelper;
        private DesktopAcrylicController? _backdropController;
        private SystemBackdropConfiguration? _backdropConfiguration;
        private DispatcherQueue? _dispatcherQueue;
        private readonly DispatcherTimer _timer;

        private NotifyIcon _trayIcon;

        private readonly LocationService _locationService = new();
        private readonly ReadingModeService _readingModeService = new();
        private SunCalculator.SunTimes _sunTimes;
        private bool _isClosing;
        private bool _isThemeChanging;
        private bool _isAutomationEnabled;
        private bool _isRefreshing;

        // Cached references — avoids repeated P/Invoke lookups
        private AppWindow? _cachedAppWindow;
        private IntPtr _cachedHwnd;

        // Pre-allocated brushes to avoid allocation per UpdateUI call
        private static readonly SolidColorBrush DarkBrush = new(Color.FromArgb(0xFF, 0x1F, 0x29, 0x37));
        private static readonly SolidColorBrush LightBrush = new(Color.FromArgb(0xFF, 0xFB, 0xBF, 0x24));

        #endregion

        #region Win32 Interop

        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int nIndex);

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr hIcon);

        #endregion

        public MainWindow()
        {
            InitializeComponent();
            Title = "Auto Theme Switcher";

            InitializeTrayIcon();
            SetWindowPositionAndSize();
            TrySetMicaBackdrop();
            InitializeWindowStyle();
            InitializeProgressBar();

            _timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(TimerIntervalSeconds) };
            _timer.Tick += Timer_Tick;

            _isAutomationEnabled = ThemeManager.LoadAutomationEnabled();
            AutomationToggleSwitch.IsOn = _isAutomationEnabled;

            _ = InitializeThemeAutomationAsync();

            Closed += MainWindow_Closed;
            KeyDown += MainWindow_KeyDown;

            _ = InitializeStartupTaskAsync();
        }

        #region Cached Window Access

        /// <summary>
        /// Returns cached AppWindow + hwnd. Avoids repeated WinRT interop lookups.
        /// </summary>
        private (AppWindow appWindow, IntPtr hwnd) GetAppWindow()
        {
            if (_cachedAppWindow == null)
            {
                _cachedHwnd = WinRT.Interop.WindowNative.GetWindowHandle(this);
                var windowId = Win32Interop.GetWindowIdFromWindow(_cachedHwnd);
                _cachedAppWindow = AppWindow.GetFromWindowId(windowId);
            }
            return (_cachedAppWindow, _cachedHwnd);
        }

        #endregion

        #region Initialization

        private void InitializeTrayIcon()
        {
            _trayIcon = new NotifyIcon();

            // In single-file publish, AppContext.BaseDirectory points to temp extraction dir.
            // Use the real exe directory instead.
            string exeDir = Path.GetDirectoryName(ThemeManager.GetExecutablePath()) ?? AppContext.BaseDirectory;
            string iconPath = Path.Combine(exeDir, "Assets", "app.ico");

            if (File.Exists(iconPath))
            {
                _trayIcon.Icon = new Icon(iconPath);
            }
            else
            {
                _trayIcon.Icon = CreateFallbackIcon();
            }

            _trayIcon.Visible = true;
            _trayIcon.Click += TrayIcon_Click;
            _trayIcon.DoubleClick += TrayIcon_DoubleClick;

            var menu = new ContextMenuStrip();
            menu.Items.Add("Open Auto Theme Switcher", null, (s, e) => ShowWindow());
            menu.Items.Add("Toggle Theme", null, (s, e) => ToggleTheme());
            menu.Items.Add(new ToolStripSeparator());

            var readingModeItem = new ToolStripMenuItem("Reading Mode");
            readingModeItem.Click += (s, e) => ToggleReadingMode();
            readingModeItem.Checked = _readingModeService.IsActive;
            menu.Items.Add(readingModeItem);

            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Refresh Location", null, (s, e) => _ = RefreshLocationAndTimesAsync());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Exit", null, (s, e) => QuitApplication());

            _readingModeService.StateChanged += (s, isActive) =>
            {
                readingModeItem.Checked = isActive;
            };
            _trayIcon.ContextMenuStrip = menu;
        }

        private static Icon CreateFallbackIcon()
        {
            var bitmap = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(bitmap))
            {
                g.Clear(Color.Transparent);
                g.FillEllipse(Brushes.Gold, new Rectangle(4, 4, 24, 24));
            }
            var hIcon = bitmap.GetHicon();
            var icon = Icon.FromHandle(hIcon);
            // Clone to detach from the HICON, then destroy the original
            var cloned = (Icon)icon.Clone();
            icon.Dispose();
            DestroyIcon(hIcon);
            return cloned;
        }

        private void SetWindowPositionAndSize()
        {
            try
            {
                var (appWindow, hwnd) = GetAppWindow();

                float dpi = GetDpiForWindow(hwnd);
                float scale = dpi / 96f;

                const int baseWidth = 480, baseHeight = 520;
                int w = (int)(baseWidth * scale);
                int h = (int)(baseHeight * scale);

                appWindow.Resize(new Windows.Graphics.SizeInt32(w, h));

                int screenW = GetSystemMetrics(0);
                int screenH = GetSystemMetrics(1);
                int taskbarH = (int)(40 * scale);

                appWindow.Move(new Windows.Graphics.PointInt32(
                    screenW - w - (int)(20 * scale),
                    screenH - h - taskbarH - (int)(40 * scale)));

                if (appWindow.Presenter is OverlappedPresenter p)
                {
                    p.IsResizable = false;
                    p.IsMaximizable = false;
                    p.IsMinimizable = true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Window positioning failed: {ex.Message}");
            }
        }

        private void InitializeWindowStyle()
        {
            if (!AppWindowTitleBar.IsCustomizationSupported()) return;

            var tb = AppWindow.TitleBar;
            tb.ExtendsContentIntoTitleBar = true;
            tb.PreferredHeightOption = TitleBarHeightOption.Standard;
            tb.IconShowOptions = ShowIconAndSystemMenu;
            tb.ButtonBackgroundColor = Colors.Transparent;
            tb.ButtonInactiveBackgroundColor = Colors.Transparent;
            tb.ButtonHoverBackgroundColor = Color.FromArgb(0x20, 0xFF, 0xFF, 0xFF);
            tb.ButtonPressedBackgroundColor = Color.FromArgb(0x40, 0xFF, 0xFF, 0xFF);
            UpdateTitleBarButtonColors();
        }

        private bool TrySetMicaBackdrop()
        {
            if (!DesktopAcrylicController.IsSupported()) return false;
            try
            {
                _wsdqHelper = new WindowsSystemDispatcherQueueHelper();
                _wsdqHelper.EnsureWindowsSystemDispatcherQueueController();
                _backdropConfiguration = new SystemBackdropConfiguration();
                _dispatcherQueue = DispatcherQueue.GetForCurrentThread();
                _backdropController = new DesktopAcrylicController();
                _backdropController.AddSystemBackdropTarget(
                    this.As<Microsoft.UI.Composition.ICompositionSupportsSystemBackdrop>());
                _backdropController.SetSystemBackdropConfiguration(_backdropConfiguration);
                return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Backdrop setup failed: {ex.Message}");
                return false;
            }
        }

        private void InitializeProgressBar()
        {
            if (SwitchProgressBar == null) return;
            SwitchProgressBar.Minimum = 0;
            SwitchProgressBar.Maximum = 100;
            SwitchProgressBar.Value = 0;
            SwitchProgressBar.CornerRadius = new CornerRadius(2);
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
                    DateTime.Today, _locationService.Latitude!.Value, _locationService.Longitude!.Value);
            }

            if (!_sunTimes.IsValid)
            {
                _sunTimes = SunCalculator.GetFallback(DateTime.Today);
            }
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
                    ThemeManager.SetTheme(shouldBeDark, _dispatcherQueue);
                    _dispatcherQueue?.TryEnqueue(() =>
                    {
                        ReapplyBackdrop();
                        UpdateTitleBarButtonColors();
                        ShowNotification($"Switched to {(shouldBeDark ? "Dark" : "Light")} theme", "info");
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
                ThemeManager.Toggle(_dispatcherQueue);
                _dispatcherQueue?.TryEnqueue(() =>
                {
                    ReapplyBackdrop();
                    UpdateTitleBarButtonColors();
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

            _dispatcherQueue?.TryEnqueue(() =>
            {
                ReadingModeToggleSwitch.IsOn = _readingModeService.IsActive;
                ReadingIntensitySlider.IsEnabled = _readingModeService.IsActive;
            });

            string state = _readingModeService.IsActive ? "Reading mode ON" : "Reading mode OFF";
            ShowNotification(state, "info");
        }

        #endregion

        #region UI Updates

        private void UpdateUI()
        {
            try
            {
                // Single DateTime.Now read — avoids ~3 redundant calls per tick
                var now = DateTime.Now;

                string greeting = now.Hour switch
                {
                    >= 5 and < 12 => "🌅 Good morning!",
                    >= 12 and < 17 => "☀️ Good afternoon!",
                    >= 17 and < 22 => "🌇 Good evening!",
                    _ => "🌙 Good night!"
                };

                LocationTextBlock.Text = _locationService.HasLocation
                    ? $"{greeting} - {_locationService.DisplayName}"
                    : greeting;

                SunriseTextBlock.Text = $"{_sunTimes.Sunrise:t}";
                SunsetTextBlock.Text = $"{_sunTimes.Sunset:t}";

                var nextSwitch = _sunTimes.GetNextSwitch(now);
                NextSwitchTextBlock.Text = $"{nextSwitch:t}";

                bool isDark = _sunTimes.IsDark(now);
                ThemeStatusTextBlock.Text = isDark ? "Dark Mode" : "Light Mode";

                if (ThemeIndicator != null)
                    ThemeIndicator.Fill = isDark ? DarkBrush : LightBrush;

                if (ThemeIcon != null)
                    ThemeIcon.Text = isDark ? "🌙" : "☀️";
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"UI update failed: {ex.Message}");
            }
        }

        private void UpdateProgressBar()
        {
            if (SwitchProgressBar == null) return;

            try
            {
                var now = DateTime.Now;
                var nextSwitch = _sunTimes.GetNextSwitch(now);
                var lastSwitch = _sunTimes.GetLastSwitch(now);

                double totalMin = (nextSwitch - lastSwitch).TotalMinutes;
                double elapsedMin = (now - lastSwitch).TotalMinutes;

                if (totalMin <= 0) return;

                double progress = Math.Clamp(elapsedMin / totalMin * 100, 0, 100);
                SwitchProgressBar.Value = progress;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Progress bar update failed: {ex.Message}");
            }
        }

        private void ReapplyBackdrop()
        {
            if (_backdropController != null && _backdropConfiguration != null)
                _backdropController.SetSystemBackdropConfiguration(_backdropConfiguration);
        }

        private void UpdateTitleBarButtonColors()
        {
            try
            {
                var tb = AppWindow.TitleBar;
                if (tb == null) return;

                bool isDark = ThemeManager.IsDarkMode();
                var color = isDark ? Colors.White : Colors.Black;
                tb.ButtonForegroundColor = color;
                tb.ButtonHoverForegroundColor = color;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Title bar color update failed: {ex.Message}");
            }
        }

        #endregion

        #region Event Handlers

        private async void Timer_Tick(object? sender, object? e)
        {
            if (!_isAutomationEnabled) return;

            if (_locationService.IsStale)
                await _locationService.RefreshAsync();

            if (DateTime.Today != _sunTimes.Sunrise.Date)
                UpdateSunTimes();

            UpdateUI();
            ApplyThemeIfNeeded();
            UpdateProgressBar();
        }

        private void MainWindow_Closed(object sender, WindowEventArgs e)
        {
            if (_isClosing) return;
            e.Handled = true;

            var (appWindow, _) = GetAppWindow();
            appWindow.Hide();
            _trayIcon.ShowBalloonTip(2000, "Auto Theme Switcher",
                "Minimized to system tray", ToolTipIcon.Info);
        }

        private void MainWindow_KeyDown(object sender, Microsoft.UI.Xaml.Input.KeyRoutedEventArgs e)
        {
            var ctrl = Microsoft.UI.Input.InputKeyboardSource
                .GetKeyStateForCurrentThread(Windows.System.VirtualKey.Control);
            if (!ctrl.HasFlag(Windows.UI.Core.CoreVirtualKeyStates.Down)) return;

            switch (e.Key)
            {
                case Windows.System.VirtualKey.T:
                    e.Handled = true;
                    ToggleTheme();
                    break;
                case Windows.System.VirtualKey.R:
                    e.Handled = true;
                    _ = RefreshLocationAndTimesAsync();
                    break;
                case Windows.System.VirtualKey.E:
                    e.Handled = true;
                    ToggleReadingMode();
                    break;
            }
        }

        private void TrayIcon_Click(object? sender, EventArgs e)
        {
            if (e is MouseEventArgs { Button: MouseButtons.Left })
                ShowWindow();
        }

        private void TrayIcon_DoubleClick(object? sender, EventArgs e) => ToggleTheme();

        private void AutomationToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            _isAutomationEnabled = ((ToggleSwitch)sender).IsOn;
            ThemeManager.SaveAutomationEnabled(_isAutomationEnabled);

            if (_isAutomationEnabled)
            {
                _timer.Start();
                UpdateUI();
                ApplyThemeIfNeeded();
                ShowNotification("Theme automation enabled", "info");
            }
            else
            {
                _timer.Stop();
                ShowNotification("Theme automation disabled", "warning");
            }
        }

        private void ReadingModeToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            var toggle = (ToggleSwitch)sender;
            if (toggle.IsOn)
            {
                _readingModeService.Activate();
                ReadingIntensitySlider.IsEnabled = true;
                ShowNotification("Reading mode enabled", "info");
            }
            else
            {
                _readingModeService.Deactivate();
                ReadingIntensitySlider.IsEnabled = false;
                ShowNotification("Reading mode disabled", "info");
            }
        }

        private void ReadingIntensitySlider_ValueChanged(object sender, Microsoft.UI.Xaml.Controls.Primitives.RangeBaseValueChangedEventArgs e)
        {
            if (!_readingModeService.IsActive) return;
            var slider = (Slider)sender;

            _readingModeService.UpdateIntensity(
                sepia: slider.Value,
                texture: slider.Value * 0.34);
        }

        private void RefreshLocationButton_Click(object sender, RoutedEventArgs e)
            => _ = RefreshLocationAndTimesAsync();

        /// <summary>
        /// Debounced refresh — prevents stacking if user clicks rapidly or timer fires mid-refresh.
        /// </summary>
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
                ShowNotification("Location updated successfully", "success");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Location refresh failed: {ex.Message}");
                LocationTextBlock.Text = "Location unavailable";
                ShowNotification("Failed to refresh location", "error");
            }
            finally
            {
                _isRefreshing = false;
            }
        }

        private async void StartupToggleSwitch_Toggled(object sender, RoutedEventArgs e)
        {
            bool enable = StartupToggleSwitch.IsOn;
            try
            {
                ThemeManager.SetStartupEnabled(enable);
                StartupToggleSwitch.IsOn = ThemeManager.IsStartupEnabled();
                ShowNotification(
                    enable ? "Application will run on startup" : "Removed from startup",
                    enable ? "success" : "info");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Startup toggle failed: {ex.Message}");
                ShowNotification("Failed to configure startup", "error");
            }
        }

        private void MinimizeButton_Click(object sender, RoutedEventArgs e)
        {
            var (appWindow, _) = GetAppWindow();
            appWindow.Hide();
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e) => QuitApplication();
        private void QuitButton_Click(object sender, RoutedEventArgs e) => QuitApplication();

        #endregion

        #region Utility

        private void ShowWindow()
        {
            try
            {
                var (appWindow, hwnd) = GetAppWindow();
                appWindow.Show();
                WindowManagement.SetForegroundWindow(hwnd);
                if (appWindow.Presenter is OverlappedPresenter p) p.Restore();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"ShowWindow failed: {ex.Message}");
            }
        }

        private void QuitApplication()
        {
            _isClosing = true;
            _timer.Stop();
            _readingModeService.Dispose();
            _trayIcon.Visible = false;
            _trayIcon.Dispose();
            Application.Current.Exit();
        }

        private void ShowNotification(string message, string type)
        {
            var icon = type switch
            {
                "error" => ToolTipIcon.Error,
                "warning" => ToolTipIcon.Warning,
                _ => ToolTipIcon.Info
            };
            _trayIcon.ShowBalloonTip(2000, "Auto Theme Switcher", message, icon);
        }

        private async Task InitializeStartupTaskAsync()
        {
            try
            {
                var task = await StartupTask.GetAsync("MyStartupTask");
                StartupToggleSwitch.IsOn = (task.State == StartupTaskState.Enabled);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Startup init failed: {ex.Message}");
                StartupToggleSwitch.IsEnabled = false;
            }
        }

        #endregion
    }

    #region Helpers

    public static class WindowManagement
    {
        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);
    }

    class WindowsSystemDispatcherQueueHelper
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct DispatcherQueueOptions
        {
            internal int dwSize;
            internal int threadType;
            internal int apartmentType;
        }

        [DllImport("CoreMessaging.dll")]
        private static extern int CreateDispatcherQueueController(
            [In] DispatcherQueueOptions options,
            [In, Out, MarshalAs(UnmanagedType.IUnknown)] ref object dispatcherQueueController);

        private object? _dispatcherQueueController;

        public void EnsureWindowsSystemDispatcherQueueController()
        {
            if (Windows.System.DispatcherQueue.GetForCurrentThread() != null) return;

            if (_dispatcherQueueController == null)
            {
                var options = new DispatcherQueueOptions
                {
                    dwSize = Marshal.SizeOf(typeof(DispatcherQueueOptions)),
                    threadType = 2,
                    apartmentType = 2
                };
                object dqc = new();
                CreateDispatcherQueueController(options, ref dqc);
                _dispatcherQueueController = dqc;
            }
        }
    }

    #endregion
}
