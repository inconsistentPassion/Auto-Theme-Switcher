using Microsoft.UI;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Media;
using Microsoft.UI.Xaml.Media.Imaging;
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Windows.UI;

namespace AutoThemeSwitcher.Services
{
    /// <summary>
    /// Manages a fullscreen, click-through overlay that simulates a paper reading experience.
    /// Combines a warm sepia tint with procedurally-generated paper grain texture.
    /// Inspired by Xiaomi HyperOS Reading Mode.
    /// </summary>
    public class ReadingModeService : IDisposable
    {
        #region Win32 Interop

        [DllImport("user32.dll", SetLastError = true)]
        private static extern int GetSystemMetrics(int nIndex);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int x, int y, int cx, int cy, uint uFlags);

        private const int GWL_EXSTYLE = -20;
        private const int WS_EX_TRANSPARENT = 0x20;
        private const int WS_EX_TOOLWINDOW = 0x80;
        private const int WS_EX_NOACTIVATE = 0x08000000;
        private static readonly IntPtr HWND_TOPMOST = new(-1);
        private const uint SWP_NOACTIVATE = 0x0010;
        private const int SM_CXSCREEN = 0;
        private const int SM_CYSCREEN = 1;

        #endregion

        private Window? _overlayWindow;
        private Grid? _sepiaGrid;
        private bool _isActive;
        private bool _isDisposed;

        public double SepiaIntensity { get; set; } = 0.35;
        public double TextureOpacity { get; set; } = 0.12;

        public bool IsActive => _isActive;

        public event EventHandler<bool>? StateChanged;

        public void Activate()
        {
            if (_isActive) return;

            try
            {
                if (_overlayWindow == null)
                    CreateOverlayWindow();

                _overlayWindow!.Activate();
                MakeClickThrough(_overlayWindow);
                _isActive = true;
                StateChanged?.Invoke(this, true);
                Debug.WriteLine("Reading mode activated");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Reading mode activate failed: {ex.Message}");
                _isActive = false;
            }
        }

        public void Deactivate()
        {
            if (!_isActive) return;

            try
            {
                _overlayWindow?.Hide();
                _isActive = false;
                StateChanged?.Invoke(this, false);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Reading mode deactivate failed: {ex.Message}");
            }
        }

        public void Toggle()
        {
            if (_isActive) Deactivate();
            else Activate();
        }

        /// <summary>
        /// Dynamically adjust intensity without destroying/rebuilding the overlay.
        /// Updates the sepia alpha and regenerates only the texture layer.
        /// </summary>
        public void UpdateIntensity(double sepia, double texture)
        {
            SepiaIntensity = Math.Clamp(sepia, 0, 1);
            TextureOpacity = Math.Clamp(texture, 0, 1);

            if (!_isActive || _overlayWindow == null) return;

            // Update sepia layer alpha in-place — no rebuild needed
            if (_sepiaGrid != null)
            {
                _sepiaGrid.Background = new SolidColorBrush(Color.FromArgb(
                    (byte)(SepiaIntensity * 255), 248, 228, 180));
            }

            // Rebuild only the texture layer
            // (find the second child of root grid)
            if (_overlayWindow.Content is Grid root && root.Children.Count >= 2
                && root.Children[1] is Grid textureGrid)
            {
                _ = ApplyPaperTextureAsync(textureGrid);
            }
        }

        #region Overlay Window

        private void CreateOverlayWindow()
        {
            _overlayWindow = new Window();

            var rootGrid = new Grid();

            _sepiaGrid = new Grid
            {
                Background = new SolidColorBrush(Color.FromArgb(
                    (byte)(SepiaIntensity * 255), 248, 228, 180))
            };

            var textureGrid = new Grid();

            var vignetteOverlay = new Grid();
            var vignetteBrush = new LinearGradientBrush
            {
                StartPoint = new Windows.Foundation.Point(0.5, 0),
                EndPoint = new Windows.Foundation.Point(0.5, 1)
            };
            vignetteBrush.GradientStops.Add(new GradientStop
            { Color = Color.FromArgb(30, 0, 0, 0), Offset = 0.0 });
            vignetteBrush.GradientStops.Add(new GradientStop
            { Color = Color.FromArgb(0, 0, 0, 0), Offset = 0.4 });
            vignetteBrush.GradientStops.Add(new GradientStop
            { Color = Color.FromArgb(0, 0, 0, 0), Offset = 0.6 });
            vignetteBrush.GradientStops.Add(new GradientStop
            { Color = Color.FromArgb(25, 0, 0, 0), Offset = 1.0 });
            vignetteOverlay.Background = vignetteBrush;

            rootGrid.Children.Add(_sepiaGrid);
            rootGrid.Children.Add(textureGrid);
            rootGrid.Children.Add(vignetteOverlay);

            _overlayWindow.Content = rootGrid;
            _overlayWindow.Title = "Reading Mode Overlay";
            _overlayWindow.ExtendsContentIntoTitleBar = true;

            _ = ApplyPaperTextureAsync(textureGrid);
        }

        private void MakeClickThrough(Window window)
        {
            try
            {
                var hwnd = WinRT.Interop.WindowNative.GetWindowHandle(window);

                int exStyle = GetWindowLong(hwnd, GWL_EXSTYLE);
                exStyle |= WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE;
                SetWindowLong(hwnd, GWL_EXSTYLE, exStyle);

                int screenW = GetSystemMetrics(SM_CXSCREEN);
                int screenH = GetSystemMetrics(SM_CYSCREEN);
                SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, screenW, screenH, SWP_NOACTIVATE);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Click-through setup failed: {ex.Message}");
            }
        }

        #endregion

        #region Paper Texture Generation

        // Precomputed hash lookup table — eliminates per-pixel random computation.
        // 256 entries is enough for seamless tiling with a simple hash.
        private static readonly double[] HashTable = InitHashTable();

        private static double[] InitHashTable()
        {
            var rng = new Random(42);
            var table = new double[256];
            for (int i = 0; i < table.Length; i++)
                table[i] = rng.NextDouble();
            return table;
        }

        /// <summary>
        /// Fast deterministic hash using precomputed lookup table.
        /// Returns [0, 1].
        /// </summary>
        private static double FastHash(int x, int y)
        {
            unchecked
            {
                int h = (x * 374761393) ^ (y * 668265263);
                h = ((h >> 16) ^ h) * 0x45d9f3b;
                h = (h >> 16) ^ h;
                return HashTable[h & 0xFF];
            }
        }

        /// <summary>
        /// Generates paper grain texture. Parallelized across rows for multi-core speedup.
        /// </summary>
        private Task ApplyPaperTextureAsync(Grid targetGrid)
        {
            return Task.Run(() =>
            {
                try
                {
                    const int size = 512;
                    byte[] pixels = new byte[size * size * 4];

                    // Parallelize across rows — each row is independent
                    Parallel.For(0, size, y =>
                    {
                        for (int x = 0; x < size; x++)
                        {
                            int offset = (y * size + x) * 4;

                            double noise = GenerateNoise(x, y, size);
                            double fiber = GenerateFiber(x, y);
                            double dots = GenerateSpecks(x, y);

                            double combined = Math.Clamp(
                                noise * 0.5 + fiber * 0.35 + dots * 0.15, 0.0, 1.0);

                            byte brightness = (byte)(200 + combined * 55);
                            byte warmth = (byte)(combined * 15);

                            pixels[offset + 0] = (byte)(brightness - warmth);
                            pixels[offset + 1] = brightness;
                            pixels[offset + 2] = (byte)(brightness + warmth);
                            pixels[offset + 3] = (byte)(TextureOpacity * 255 * combined);
                        }
                    });

                    // Must update UI on dispatcher thread
                    var dispatcher = _overlayWindow?.DispatcherQueue;
                    if (dispatcher == null) return;

                    dispatcher.TryEnqueue(async () =>
                    {
                        try
                        {
                            var bitmap = new WriteableBitmap(size, size);
                            using var stream = bitmap.PixelBuffer.AsStream();
                            await stream.WriteAsync(pixels, 0, pixels.Length);
                            stream.Position = 0;
                            await bitmap.SetSourceAsync(stream.AsRandomAccessStream());

                            var imageBrush = new ImageBrush
                            {
                                ImageSource = bitmap,
                                Stretch = Stretch.None,
                                AlignmentX = AlignmentX.Left,
                                AlignmentY = AlignmentY.Top,
                                Transform = new ScaleTransform { ScaleX = 1.5, ScaleY = 1.5 }
                            };
                            targetGrid.Background = imageBrush;
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"Texture bitmap apply failed: {ex.Message}");
                        }
                    });
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Paper texture generation failed: {ex.Message}");
                }
            });
        }

        private static double GenerateNoise(int x, int y, int size)
        {
            double total = 0;
            double amplitude = 1.0;
            double maxAmplitude = 0;

            for (int octave = 0; octave < 4; octave++)
            {
                int cellSize = Math.Max(2, size >> (octave + 3)); // bit shift instead of Pow

                int cellX = x / cellSize;
                int cellY = y / cellSize;
                double fx = (x % cellSize) / (double)cellSize;
                double fy = (y % cellSize) / (double)cellSize;

                double v = Bilinear(
                    FastHash(cellX, cellY), FastHash(cellX + 1, cellY),
                    FastHash(cellX, cellY + 1), FastHash(cellX + 1, cellY + 1),
                    fx, fy);

                total += v * amplitude;
                maxAmplitude += amplitude;
                amplitude *= 0.5;
            }

            return total / maxAmplitude;
        }

        private static double GenerateFiber(int x, int y)
        {
            double f1 = Math.Sin(y * 0.8 + x * 0.05) * 0.5 + 0.5;
            double f2 = Math.Sin(y * 1.3 + x * 0.03 + 2.0) * 0.5 + 0.5;
            double f3 = Math.Sin(y * 0.3 + x * 0.08 + 4.0) * 0.5 + 0.5;
            return f1 * 0.4 + f2 * 0.35 + f3 * 0.25;
        }

        private static double GenerateSpecks(int x, int y)
        {
            double h = FastHash(x * 7 + 3, y * 11 + 5);
            return h > 0.97 ? h * 0.8 : 0.0;
        }

        private static double Bilinear(double v00, double v10, double v01, double v11, double fx, double fy)
        {
            double top = v00 + (v10 - v00) * fx;       // slightly fewer ops than v00*(1-fx)+v10*fx
            double bottom = v01 + (v11 - v01) * fx;
            return top + (bottom - top) * fy;
        }

        #endregion

        public void Dispose()
        {
            if (_isDisposed) return;
            _isDisposed = true;
            Deactivate();
            _overlayWindow = null;
        }
    }
}
