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

        /// <summary>
        /// Returns true if the system is currently in dark mode.
        /// Reads directly from the registry — no fragile color heuristic.
        /// </summary>
        public static bool IsDarkMode()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(ThemeRegPath);
                var value = key?.GetValue("AppsUseLightTheme");
                // 0 = dark, 1 = light (or null = default light)
                return value is int v && v == 0;
            }
            catch
            {
                return false;
            }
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

                // Write both registry keys (system + apps)
                using (var key = Registry.CurrentUser.CreateSubKey(ThemeRegPath, writable: true))
                {
                    if (key != null)
                    {
                        key.SetValue("SystemUsesLightTheme", value, RegistryValueKind.DWord);
                        key.SetValue("AppsUseLightTheme", value, RegistryValueKind.DWord);
                    }
                }

                // Broadcast to all windows so Explorer, Settings, etc. update
                SendMessageTimeout(
                    new IntPtr(HWND_BROADCAST), WM_SETTINGCHANGE,
                    IntPtr.Zero, "ImmersiveColorSet",
                    SMTO_NORMAL, 1000, out _);

                // Update the WinUI app's own theme
                dispatcherQueue?.TryEnqueue(DispatcherQueuePriority.Normal, () =>
                {
                    try
                    {
                        if (Application.Current != null)
                        {
                            Application.Current.RequestedTheme =
                                dark ? ApplicationTheme.Dark : ApplicationTheme.Light;
                        }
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

        /// <summary>
        /// Toggle between light and dark.
        /// </summary>
        public static void Toggle(DispatcherQueue? dispatcherQueue = null)
        {
            SetTheme(!IsDarkMode(), dispatcherQueue);
        }

        #region Automation Setting (Registry)

        private const string AppRegPath = @"SOFTWARE\AutoThemeSwitcher";

        public static bool LoadAutomationEnabled()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(AppRegPath);
                return key?.GetValue("AutomationEnabled") is int v && v == 1;
            }
            catch
            {
                return true; // default enabled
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

        #endregion
    }
}
