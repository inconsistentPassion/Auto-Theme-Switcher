# 🌓 Auto Theme Switcher

[![License: GPL-3.0](https://img.shields.io/badge/License-GPL%203.0-blue.svg)](https://opensource.org/licenses/GPL-3.0)
[![Platform](https://img.shields.io/badge/Platform-Windows%2011-brightgreen.svg)]()
[![C#](https://img.shields.io/badge/Language-C%23-purple.svg)]()

Automatically switch between light and dark themes based on sunrise and sunset times. Set it and forget it.

## ✨ Features

- 🔄 Automatic theme switching based on natural daylight
- 🌅 Real-time sunrise/sunset calculations (NOAA algorithm)
- ⏰ Progress bar showing time until next switch
- 🔔 System tray integration with context menu
- ⌨️ Keyboard shortcuts (Ctrl+T to toggle, Ctrl+R to refresh)
- 💾 Offline fallback — cached location works without internet
- 🚀 Starts with Windows (optional)

## 📥 Download

Grab the latest release from the [releases page](https://github.com/inconsistentPassion/Auto-Theme-Switcher/releases), unzip, and run `Auto Theme Switch.exe`.

## 🔨 Building from Source

### Prerequisites

- [Visual Studio 2022](https://visualstudio.microsoft.com/) (17.4+) with **.NET Desktop Development** workload
- [Windows 11 SDK](https://developer.microsoft.com/en-us/windows/downloads/windows-sdk/) (10.0.22621.0+)
- [.NET 6 SDK](https://dotnet.microsoft.com/download/dotnet/6.0) or later

### Steps

```bash
git clone https://github.com/inconsistentPassion/Auto-Theme-Switcher.git
cd Auto-Theme-Switcher
```

Open `Auto Theme Switcher.sln` in Visual Studio, select **Release | x64**, and build.

Or from the command line:

```bash
dotnet restore "Auto Theme Switcher.sln"
dotnet build "Auto Theme Switcher.sln" -c Release
```

The packaged output will be in `Auto Theme Switcher/bin/x64/Release/`.

## 🏗️ Architecture

```
Auto Theme Switcher/
├── MainWindow.xaml.cs       # UI, tray icon, event wiring
├── Services/
│   ├── SunCalculator.cs     # Pure sunrise/sunset math (NOAA)
│   ├── LocationService.cs   # Geolocation + caching + persistence
│   └── ThemeManager.cs      # Registry-based theme toggle (no PowerShell)
├── App.xaml / App.xaml.cs   # Application entry point
└── Assets/                  # Icons, fonts, splash screen
```

- **SunCalculator** — stateless math, no dependencies, easy to test
- **LocationService** — handles geolocation API, reverse geocoding, disk cache with atomic writes
- **ThemeManager** — reads/writes Windows registry directly, broadcasts `WM_SETTINGCHANGE`, no shell process needed

## ⚙️ How It Works

1. Gets your location via Windows Geolocation API
2. Calculates sunrise/sunset using the NOAA solar position algorithm
3. Writes the Windows registry key `HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize` directly
4. Broadcasts `WM_SETTINGCHANGE` so Explorer and other apps pick up the change
5. Checks every 60 seconds; refreshes location every 6 hours

## 🖥️ System Requirements

- Windows 11
- .NET Runtime 6.0+
- Location services enabled in Windows Settings

## 🤝 Contributing

1. Fork the repo
2. Create a feature branch (`git checkout -b feature/my-feature`)
3. Make your changes
4. Test on Windows 11
5. Submit a pull request

Please open an issue first for large changes to discuss the approach.

## 📝 License

GPL-3.0 — see [LICENSE](LICENSE) for details.
