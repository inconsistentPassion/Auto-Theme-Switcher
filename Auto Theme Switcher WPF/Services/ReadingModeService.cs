using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace AutoThemeSwitcher.Services
{
    /// <summary>
    /// Click-through fullscreen overlay simulating paper reading mode.
    /// Warm sepia tint + procedural paper grain texture.
    /// </summary>
    public class ReadingModeService : IDisposable
    {
        #region Win32

        [DllImport("user32.dll")]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int x, int y, int cx, int cy, uint uFlags);

        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_TRANSPARENT = 0x20;
        private const int WS_EX_TOOLWINDOW = 0x80;
        private static readonly IntPtr HWND_TOPMOST = new(-1);
        private const uint SWP_NOACTIVATE = 0x0010;

        #endregion

        private Window? _overlay;
        private Grid? _sepiaGrid;
        private bool _isActive;
        private bool _disposed;

        public double SepiaIntensity { get; set; } = 0.35;
        public double TextureOpacity { get; set; } = 0.12;
        public bool IsActive => _isActive;

        public event EventHandler<bool>? StateChanged;

        public void Activate()
        {
            if (_isActive) return;

            if (_overlay == null)
                CreateOverlay();

            _overlay!.Show();
            MakeClickThrough(_overlay);
            _isActive = true;
            StateChanged?.Invoke(this, true);
        }

        public void Deactivate()
        {
            if (!_isActive) return;
            _overlay?.Hide();
            _isActive = false;
            StateChanged?.Invoke(this, false);
        }

        public void Toggle()
        {
            if (_isActive) Deactivate();
            else Activate();
        }

        public void UpdateIntensity(double sepia, double texture)
        {
            SepiaIntensity = Math.Clamp(sepia, 0, 1);
            TextureOpacity = Math.Clamp(texture, 0, 1);

            if (!_isActive || _overlay == null) return;

            // Update sepia layer in-place
            if (_sepiaGrid != null)
            {
                _sepiaGrid.Background = new SolidColorBrush(
                    Color.FromArgb((byte)(SepiaIntensity * 255), 248, 228, 180));
            }

            // Regenerate texture
            if (_overlay.Content is Grid root && root.Children.Count >= 2
                && root.Children[1] is Grid textureGrid)
            {
                _ = GenerateTextureAsync(textureGrid);
            }
        }

        #region Overlay Creation

        private void CreateOverlay()
        {
            _overlay = new Window
            {
                WindowStyle = WindowStyle.None,
                AllowsTransparency = true,
                WindowState = WindowState.Maximized,
                Topmost = true,
                ShowInTaskbar = false,
                ShowActivated = false,
                Background = Brushes.Transparent,
                Title = "Reading Mode Overlay",
                Opacity = 1.0
            };

            var root = new Grid();

            // Layer 1: Warm sepia
            _sepiaGrid = new Grid
            {
                Background = new SolidColorBrush(
                    Color.FromArgb((byte)(SepiaIntensity * 255), 248, 228, 180))
            };

            // Layer 2: Paper texture
            var textureGrid = new Grid();

            // Layer 3: Vignette
            var vignette = new Grid();
            var brush = new LinearGradientBrush
            {
                StartPoint = new System.Windows.Point(0.5, 0),
                EndPoint = new System.Windows.Point(0.5, 1)
            };
            brush.GradientStops.Add(new GradientStop(Color.FromArgb(30, 0, 0, 0), 0.0));
            brush.GradientStops.Add(new GradientStop(Color.FromArgb(0, 0, 0, 0), 0.4));
            brush.GradientStops.Add(new GradientStop(Color.FromArgb(0, 0, 0, 0), 0.6));
            brush.GradientStops.Add(new GradientStop(Color.FromArgb(25, 0, 0, 0), 1.0));
            vignette.Background = brush;

            root.Children.Add(_sepiaGrid);
            root.Children.Add(textureGrid);
            root.Children.Add(vignette);

            _overlay.Content = root;

            // Generate texture on background thread
            _ = GenerateTextureAsync(textureGrid);
        }

        private void MakeClickThrough(Window window)
        {
            try
            {
                var hwnd = new WindowInteropHelper(window).Handle;
                int exStyle = GetWindowLong(hwnd, GWL_EXSTYLE);
                exStyle |= WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW;
                SetWindowLong(hwnd, GWL_EXSTYLE, exStyle);
                SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                    SWP_NOACTIVATE | 0x0001 | 0x0002); // NOMOVE | NOSIZE
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Click-through failed: {ex.Message}");
            }
        }

        #endregion

        #region Texture Generation

        private static readonly double[] HashTable = InitHashTable();

        private static double[] InitHashTable()
        {
            var rng = new Random(42);
            var t = new double[256];
            for (int i = 0; i < t.Length; i++) t[i] = rng.NextDouble();
            return t;
        }

        private static double FastHash(int x, int y)
        {
            unchecked
            {
                int h = (x * 374761393) ^ (y * 668265263);
                h = ((h >> 16) ^ h) * 0x45d9f3b;
                h = ((h >> 16) ^ h);
                return HashTable[h & 0xFF];
            }
        }

        private Task GenerateTextureAsync(Grid target)
        {
            return Task.Run(() =>
            {
                try
                {
                    const int size = 512;
                    byte[] pixels = new byte[size * size * 4];

                    Parallel.For(0, size, y =>
                    {
                        for (int x = 0; x < size; x++)
                        {
                            int o = (y * size + x) * 4;

                            double noise = Noise(x, y, size);
                            double fiber = Fiber(x, y);
                            double speck = Speck(x, y);

                            double c = Math.Clamp(noise * 0.5 + fiber * 0.35 + speck * 0.15, 0, 1);
                            byte b = (byte)(200 + c * 55);
                            byte w = (byte)(c * 15);

                            pixels[o + 0] = (byte)(b - w);
                            pixels[o + 1] = b;
                            pixels[o + 2] = (byte)(b + w);
                            pixels[o + 3] = (byte)(TextureOpacity * 255 * c);
                        }
                    });

                    // Marshal back to UI thread
                    Application.Current.Dispatcher.Invoke(() =>
                    {
                        try
                        {
                            var bmp = BitmapFactory.New(size, size);
                            bmp.WritePixels(
                                new Int32Rect(0, 0, size, size),
                                pixels, size * 4, 0);

                            var brush = new ImageBrush(bmp)
                            {
                                Stretch = Stretch.None,
                                AlignmentX = AlignmentX.Left,
                                AlignmentY = AlignmentY.Top,
                                Transform = new ScaleTransform(1.5, 1.5),
                                TileMode = TileMode.Tile,
                                Viewport = new Rect(0, 0, size * 1.5, size * 1.5),
                                ViewportUnits = BrushMappingMode.Absolute
                            };
                            target.Background = brush;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"Texture apply failed: {ex.Message}");
                        }
                    });
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Texture generation failed: {ex.Message}");
                }
            });
        }

        private static double Noise(int x, int y, int size)
        {
            double total = 0, amp = 1, maxAmp = 0;

            for (int oct = 0; oct < 4; oct++)
            {
                int cell = Math.Max(2, size >> (oct + 3));
                int cx = x / cell, cy = y / cell;
                double fx = (x % cell) / (double)cell;
                double fy = (y % cell) / (double)cell;

                double v = Bilinear(
                    FastHash(cx, cy), FastHash(cx + 1, cy),
                    FastHash(cx, cy + 1), FastHash(cx + 1, cy + 1), fx, fy);

                total += v * amp;
                maxAmp += amp;
                amp *= 0.5;
            }
            return total / maxAmp;
        }

        private static double Fiber(int x, int y)
        {
            double f1 = Math.Sin(y * 0.8 + x * 0.05) * 0.5 + 0.5;
            double f2 = Math.Sin(y * 1.3 + x * 0.03 + 2.0) * 0.5 + 0.5;
            double f3 = Math.Sin(y * 0.3 + x * 0.08 + 4.0) * 0.5 + 0.5;
            return f1 * 0.4 + f2 * 0.35 + f3 * 0.25;
        }

        private static double Speck(int x, int y)
        {
            double h = FastHash(x * 7 + 3, y * 11 + 5);
            return h > 0.97 ? h * 0.8 : 0.0;
        }

        private static double Bilinear(double v00, double v10, double v01, double v11, double fx, double fy)
        {
            return (v00 + (v10 - v00) * fx) + ((v01 + (v11 - v01) * fx) - (v00 + (v10 - v00) * fx)) * fy;
        }

        #endregion

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Deactivate();
            _overlay?.Close();
            _overlay = null;
        }
    }
}
