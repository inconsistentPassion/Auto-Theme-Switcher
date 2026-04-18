using Microsoft.Win32;
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace AutoThemeSwitcher.Services
{
    public static class ThemeManager
    {
        private const string ThemeRegPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize";
        private const string AppRegPath = @"SOFTWARE\AutoThemeSwitcher";
        private const string RunKeyPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run";

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessageTimeout(
            IntPtr hWnd, int Msg, IntPtr wParam, string lParam,
            uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

        private const int HWND_BROADCAST = 0xFFFF;
        private const int WM_SETTINGCHANGE = 0x001A;
        private const uint SMTO_NORMAL = 0x0;

        private static readonly string ImmersiveColorSet = "ImmersiveColorSet";
        private static readonly IntPtr HwndBroadcast = new(HWND_BROADCAST);

        // Cache
        private static bool? _cachedIsDark;
        private static DateTime _cacheTime;
        private static readonly TimeSpan CacheTtl = TimeSpan.FromSeconds(30);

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

        public static void SetTheme(bool dark)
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

                _cachedIsDark = dark;
                _cacheTime = DateTime.UtcNow;

                SendMessageTimeout(
                    HwndBroadcast, WM_SETTINGCHANGE,
                    IntPtr.Zero, ImmersiveColorSet,
                    SMTO_NORMAL, 1000, out _);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SetTheme failed: {ex.Message}");
            }
        }

        public static void Toggle() => SetTheme(!IsDarkMode());

        #region Automation Setting

        public static bool LoadAutomationEnabled()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(AppRegPath);
                return key?.GetValue("AutomationEnabled") is int v && v == 1;
            }
            catch { return true; }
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

        #region Startup (Registry Run key — works in single-file, no MSIX needed)

        public static bool IsStartupEnabled()
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath);
                return key?.GetValue("AutoThemeSwitcher") != null;
            }
            catch { return false; }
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

        public static string GetExecutablePath()
        {
            return Environment.ProcessPath
                ?? System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName
                ?? AppContext.BaseDirectory;
        }

        #endregion
    }
}
