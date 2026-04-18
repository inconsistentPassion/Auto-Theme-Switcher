using Microsoft.UI.Dispatching;
using Microsoft.UI.Xaml;
using Microsoft.Win32;
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using WinRT;

namespace AutoThemeSwitcher.Services
{
    /// <summary>
    /// Manages Windows light/dark theme switching via direct registry access.
    /// No PowerShell dependency — faster, more reliable, no shell injection risk.
    /// </summary>
    public static class ThemeManager
    {
        private const string ThemeRegPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize";

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessageTimeout(
            IntPtr hWnd, int Msg, IntPtr wParam, string lParam,
            uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

        private const int HWND_BROADCAST = 0xFFFF;
        private const int WM_SETTINGCHANGE = 0x001A;
        private const uint SMTO_NORMAL = 0x0;

        // Cached to avoid allocating a new string on every broadcast
        private static readonly string ImmersiveColorSet = "ImmersiveColorSet";
        private static readonly IntPtr HwndBroadcast = new(HWND_BROADCAST);

        // Cache dark mode state to reduce registry reads (60s timer ticks)
        private static bool? _cachedIsDark;
        private static DateTime _cacheTime;
        private static readonly TimeSpan CacheTtl = TimeSpan.FromSeconds(30);

        /// <summary>
        /// Returns true if the system is currently in dark mode.
        /// Uses a short-lived cache to avoid reading the registry every tick.
        /// Cache is invalidated when SetTheme writes to registry.
        /// </summary>
        public static bool IsDarkMode()
        {
            if (_cachedIsDark.HasValue && (DateTime.UtcNow - _cacheTime) < CacheTtl)
                return _cachedIsDark.Value;

            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(ThemeRegPath);
                _cachedIsDark = key?.GetValue("AppsUseLightTheme") is int v && v == 0;
            }
            catch
            {
                _cachedIsDark = false;
            }

            _cacheTime = DateTime.UtcNow;
            return _cachedIsDark.Value;
        }

        /// <summary>
        /// Set the system theme to light or dark.
        /// Writes registry directly, broadcasts the change, then updates the app theme.
        /// </summary>
        public static void SetTheme(bool dark, DispatcherQueue? dispatcherQueue = null)
        {
            try
            {
                int value = dark ? 0 : 1;

                using (var key = Registry.CurrentUser.CreateSubKey(ThemeRegPath, writable: true))
                {
                    if (key != null)
                    {
                        key.SetValue("SystemUsesLightTheme", value, RegistryValueKind.DWord);
                        key.SetValue("AppsUseLightTheme", value, RegistryValueKind.DWord);
                    }
                }

                // Invalidate cache immediately after writing
                _cachedIsDark = dark;
                _cacheTime = DateTime.UtcNow;

                SendMessageTimeout(
                    HwndBroadcast, WM_SETTINGCHANGE,
                    IntPtr.Zero, ImmersiveColorSet,
                    SMTO_NORMAL, 1000, out _);

                dispatcherQueue?.TryEnqueue(DispatcherQueuePriority.Normal, () =>
                {
                    try
                    {
                        if (Application.Current != null)
                            Application.Current.RequestedTheme =
                                dark ? ApplicationTheme.Dark : ApplicationTheme.Light;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"App theme update failed: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SetTheme failed: {ex.Message}");
            }
        }

        public static void Toggle(DispatcherQueue? dispatcherQueue = null)
        {
            SetTheme(!IsDarkMode(), dispatcherQueue);
        }

        #region Automation & Startup Settings (Registry)

        private const string AppRegPath = @"SOFTWARE\AutoThemeSwitcher";
        private const string RunKeyPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run";

        public static bool LoadAutomationEnabled()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(AppRegPath);
                return key?.GetValue("AutomationEnabled") is int v && v == 1;
            }
            catch
            {
                return true;
            }
        }

        public static void SaveAutomationEnabled(bool enabled)
        {
            try
            {
                using var key = Registry.CurrentUser.CreateSubKey(AppRegPath, writable: true);
                key?.SetValue("AutomationEnabled", enabled ? 1 : 0, RegistryValueKind.DWord);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SaveAutomationEnabled failed: {ex.Message}");
            }
        }

        /// <summary>
        /// Startup via Registry Run key (works in unpackaged/single-file mode).
        /// Replaces MSIX StartupTask which requires AppxManifest.
        /// </summary>
        public static bool IsStartupEnabled()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath);
                return key?.GetValue("AutoThemeSwitcher") != null;
            }
            catch
            {
                return false;
            }
        }

        public static void SetStartupEnabled(bool enabled)
        {
            try
            {
                using var key = Registry.CurrentUser.CreateSubKey(RunKeyPath, writable: true);
                if (key == null) return;

                if (enabled)
                {
                    string exePath = GetExecutablePath();
                    key.SetValue("AutoThemeSwitcher", $"\"{exePath}\"", RegistryValueKind.String);
                }
                else
                {
                    key.DeleteValue("AutoThemeSwitcher", throwOnMissingValue: false);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SetStartupEnabled failed: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns the real executable path, accounting for single-file extraction.
        /// </summary>
        public static string GetExecutablePath()
        {
            return System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName
                ?? Environment.ProcessPath
                ?? AppContext.BaseDirectory;
        }

        #endregion
    }
}
