using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace TaskbarSnow
{
    internal static class NativeMethods
    {
        public const int WS_POPUP = unchecked((int)0x80000000);
        public const int WS_EX_TOPMOST = 0x00000008;
        public const int WS_EX_TRANSPARENT = 0x00000020;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_LAYERED = 0x00080000;
        public const int WS_EX_NOACTIVATE = 0x08000000;

        public const int WM_MOUSEACTIVATE = 0x0021;
        public const int WM_NCHITTEST = 0x0084;
        public const int MA_NOACTIVATE = 3;
        public const int HTTRANSPARENT = -1;

        public const int ULW_ALPHA = 0x00000002;
        public const byte AC_SRC_OVER = 0x00;
        public const byte AC_SRC_ALPHA = 0x01;

        public const uint DIB_RGB_COLORS = 0;
        public const int BI_RGB = 0;

        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;
        public const uint SWP_NOOWNERZORDER = 0x0200;

        public const uint GW_HWNDPREV = 3;
        public const uint MONITOR_DEFAULTTONEAREST = 2;

        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;

            public int Width { get { return Right - Left; } }
            public int Height { get { return Bottom - Top; } }
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;

            public POINT(int x, int y)
            {
                X = x;
                Y = y;
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SIZE
        {
            public int Width;
            public int Height;

            public SIZE(int width, int height)
            {
                Width = width;
                Height = height;
            }
        }

        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        public struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
            public int bmiColors;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public int dwFlags;
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool SetWindowPos(
            IntPtr hWnd,
            IntPtr hWndInsertAfter,
            int X,
            int Y,
            int cx,
            int cy,
            uint uFlags);

        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool UpdateLayeredWindow(
            IntPtr hwnd,
            IntPtr hdcDst,
            ref POINT pptDst,
            ref SIZE psize,
            IntPtr hdcSrc,
            ref POINT pptSrc,
            int crKey,
            ref BLENDFUNCTION pblend,
            int dwFlags);

        [DllImport("user32.dll")]
        public static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("user32.dll")]
        public static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

        [DllImport("user32.dll")]
        public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

        [DllImport("user32.dll")]
        public static extern IntPtr SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool DestroyIcon(IntPtr hIcon);

        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern IntPtr CreateDIBSection(
            IntPtr hdc,
            ref BITMAPINFO pbmi,
            uint iUsage,
            out IntPtr ppvBits,
            IntPtr hSection,
            uint dwOffset);

        [DllImport("gdi32.dll")]
        public static extern IntPtr SelectObject(IntPtr hdc, IntPtr hgdiobj);

        [DllImport("gdi32.dll")]
        public static extern bool DeleteObject(IntPtr hObject);

        [DllImport("shell32.dll")]
        public static extern int SHQueryUserNotificationState(out int pquns);

        public static void EnablePerMonitorDpiAwareness()
        {
            try
            {
                // DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = (DPI_AWARENESS_CONTEXT)-4
                SetProcessDpiAwarenessContext(new IntPtr(-4));
                return;
            }
            catch
            {
            }

            try
            {
                SetProcessDPIAware();
            }
            catch
            {
            }
        }
    }

    internal sealed class AppSettings
    {
        private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string RunValueName = "TaskbarSnow";

        public bool Enabled;
        public bool ShowFrost;
        public int ZoneMode;   // 0 = Только панель задач, 1 = Панель задач + чуть выше
        public int Intensity;  // 0 = Лёгкий, 1 = Средний, 2 = Снегопад

        private readonly string filePath;

        public AppSettings(string path)
        {
            filePath = path;
            Enabled = true;
            ShowFrost = true;
            ZoneMode = 0;
            Intensity = 1;
        }

        public static AppSettings Load(string path)
        {
            AppSettings settings = new AppSettings(path);
            try
            {
                if (!File.Exists(path))
                {
                    return settings;
                }

                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (line.Length == 0 || line.StartsWith("#"))
                    {
                        continue;
                    }

                    int eq = line.IndexOf('=');
                    if (eq <= 0)
                    {
                        continue;
                    }

                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();

                    if (key == "Enabled")
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.Enabled = b;
                        }
                    }
                    else if (key == "ShowFrost")
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.ShowFrost = b;
                        }
                    }
                    else if (key == "ZoneMode")
                    {
                        int n;
                        if (int.TryParse(val, out n) && (n == 0 || n == 1))
                        {
                            settings.ZoneMode = n;
                        }
                    }
                    else if (key == "Intensity")
                    {
                        int n;
                        if (int.TryParse(val, out n) && n >= 0 && n <= 2)
                        {
                            settings.Intensity = n;
                        }
                    }
                }
            }
            catch
            {
            }

            return settings;
        }

        public void Save()
        {
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("Enabled=" + Enabled.ToString());
                sb.AppendLine("ShowFrost=" + ShowFrost.ToString());
                sb.AppendLine("ZoneMode=" + ZoneMode.ToString());
                sb.AppendLine("Intensity=" + Intensity.ToString());
                File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
            }
            catch
            {
            }
        }

        public static bool IsAutostartEnabled()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunKeyPath, false))
                {
                    if (key == null)
                    {
                        return false;
                    }

                    object val = key.GetValue(RunValueName);
                    return val != null && val.ToString().Length > 0;
                }
            }
            catch
            {
                return false;
            }
        }

        public static bool SetAutostart(bool enable)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunKeyPath, true))
                {
                    if (key == null)
                    {
                        return false;
                    }

                    if (enable)
                    {
                        string exe = "\"" + Application.ExecutablePath + "\"";
                        key.SetValue(RunValueName, exe);
                    }
                    else
                    {
                        if (key.GetValue(RunValueName) != null)
                        {
                            key.DeleteValue(RunValueName, false);
                        }
                    }

                    return true;
                }
            }
            catch
            {
                return false;
            }
        }
    }

    internal sealed class SnowRenderer
    {
        private struct Flake
        {
            public double X;
            public double Y;
            public double SpeedY;
            public double WindX;
            public double SwayAmp;
            public double SwayFreq;
            public double Phase;
            public double TwinkleFreq;
            public double BaseAlpha;
            public int SpriteIndex;
        }

        private sealed class FlakeSprite
        {
            public readonly int Size;
            public readonly byte[] Alphas;
            public readonly byte R;
            public readonly byte G;
            public readonly byte B;

            public FlakeSprite(int size, double sigma, byte r, byte g, byte b)
            {
                Size = size;
                Alphas = new byte[size * size];
                R = r;
                G = g;
                B = b;

                double center = (size - 1) * 0.5;
                double maxRadius = size * 0.5;

                for (int y = 0; y < size; y++)
                {
                    double dy = y - center;
                    for (int x = 0; x < size; x++)
                    {
                        double dx = x - center;
                        double dist = Math.Sqrt(dx * dx + dy * dy);
                        if (dist >= maxRadius)
                        {
                            Alphas[y * size + x] = 0;
                            continue;
                        }

                        double edgeFade = 1.0 - (dist / maxRadius);
                        double core = Math.Exp(-(dist * dist) / (2.0 * sigma * sigma));
                        double val = core * (0.35 + 0.65 * edgeFade);
                        int a = (int)Math.Round(val * 255.0);
                        if (a < 0) a = 0;
                        if (a > 255) a = 255;
                        Alphas[y * size + x] = (byte)a;
                    }
                }
            }
        }

        private readonly Random rng;
        private readonly List<Flake> flakes;
        private FlakeSprite[] sprites;
        private int[] framePixels;
        private int[] frostPixels;

        private int width;
        private int height;
        private int trayHeight;
        private int intensity;
        private double elapsed;
        private double spriteScale;

        public int Width { get { return width; } }
        public int Height { get { return height; } }
        public int[] FramePixels { get { return framePixels; } }

        public SnowRenderer(int seed)
        {
            rng = new Random(seed);
            flakes = new List<Flake>();
            intensity = 1;
            spriteScale = 1.0;
            BuildSprites(1.0);
        }

        private void BuildSprites(double scale)
        {
            spriteScale = scale;
            int[] baseSizes = new int[] { 3, 5, 7, 9, 11 };
            double[] baseSigmas = new double[] { 0.85, 1.25, 1.75, 2.25, 2.75 };
            byte[] rs = new byte[] { 236, 242, 248, 252, 255 };
            byte[] gs = new byte[] { 244, 248, 252, 254, 255 };
            byte[] bs = new byte[] { 255, 255, 255, 255, 255 };

            sprites = new FlakeSprite[baseSizes.Length];
            for (int i = 0; i < baseSizes.Length; i++)
            {
                int sz = (int)Math.Round(baseSizes[i] * scale);
                if (sz % 2 == 0) sz++;
                if (sz < 3) sz = 3;
                double sig = baseSigmas[i] * scale;
                sprites[i] = new FlakeSprite(sz, sig, rs[i], gs[i], bs[i]);
            }
        }

        public void Configure(int newWidth, int newHeight, int newTrayHeight, int newIntensity)
        {
            if (newWidth < 1) newWidth = 1;
            if (newHeight < 1) newHeight = 1;
            if (newTrayHeight < 16) newTrayHeight = newHeight;

            bool sizeChanged = (newWidth != width) || (newHeight != height) || (newTrayHeight != trayHeight);
            bool intensityChanged = (newIntensity != intensity);

            if (!sizeChanged && !intensityChanged)
            {
                return;
            }

            width = newWidth;
            height = newHeight;
            trayHeight = newTrayHeight;
            intensity = newIntensity;

            double scale = Math.Max(1.0, Math.Min(2.2, trayHeight / 48.0));
            if (Math.Abs(scale - spriteScale) > 0.05)
            {
                BuildSprites(scale);
            }

            if (sizeChanged)
            {
                framePixels = new int[width * height];
                frostPixels = new int[width * height];
                BuildFrostLayer();
            }

            SeedFlakes();
        }

        private void BuildFrostLayer()
        {
            Array.Clear(frostPixels, 0, frostPixels.Length);

            double scale = Math.Max(1.0, trayHeight / 48.0);
            int mistHeight = Math.Max(12, Math.Min(height, (int)Math.Round(trayHeight * 0.42)));
            int bottomStart = height - mistHeight;

            double p1 = rng.NextDouble() * Math.PI * 2.0;
            double p2 = rng.NextDouble() * Math.PI * 2.0;
            double p3 = rng.NextDouble() * Math.PI * 2.0;
            double p4 = rng.NextDouble() * Math.PI * 2.0;

            double[] moundHeights = new double[width];
            for (int x = 0; x < width; x++)
            {
                double nx = x / scale;
                double wave =
                    Math.Sin(nx * 0.0091 + p1) * 0.42 +
                    Math.Sin(nx * 0.0237 + p2) * 0.28 +
                    Math.Sin(nx * 0.0583 + p3) * 0.18 +
                    Math.Sin(nx * 0.1310 + p4) * 0.12;
                double norm = (wave + 1.0) * 0.5;
                moundHeights[x] = (2.6 + norm * 5.8) * scale;
            }

            // Мягкая верхняя и нижняя ледяная дымка + органический сугроб у нижней кромки
            for (int y = bottomStart; y < height; y++)
            {
                int rowOffset = y * width;
                double distFromBottom = (height - 1) - y;
                double mistT = 1.0 - (distFromBottom / (double)mistHeight);
                if (mistT < 0.0) mistT = 0.0;
                double mistAlpha = mistT * mistT * mistT * 42.0;

                for (int x = 0; x < width; x++)
                {
                    double crest = moundHeights[x];
                    double driftAlpha = 0.0;

                    if (distFromBottom <= crest + 2.5 * scale)
                    {
                        double edgePos = (crest - distFromBottom) / (2.5 * scale);
                        double coverage = SmoothStep(-1.0, 1.0, edgePos);
                        double depthFactor = 0.55 + 0.45 * Math.Min(1.0, Math.Max(0.0, (crest - distFromBottom + 1.0) / Math.Max(1.0, crest)));
                        driftAlpha = coverage * depthFactor * 158.0;
                    }

                    double totalAlphaD = mistAlpha + driftAlpha * (1.0 - mistAlpha / 255.0);
                    int a = (int)Math.Round(totalAlphaD);
                    if (a <= 0)
                    {
                        continue;
                    }
                    if (a > 255) a = 255;

                    // Плавный переход оттенка: более холодный голубоватый иней вверху, чище снег к краю
                    double snowMix = Math.Min(1.0, driftAlpha / 120.0);
                    int r = (int)Math.Round(218 + (248 - 218) * snowMix);
                    int g = (int)Math.Round(236 + (252 - 236) * snowMix);
                    int b = 255;

                    frostPixels[rowOffset + x] = PackPremultiplied(a, r, g, b);
                }
            }

            // Рассеянные кристаллики инея / снежной пыли вдоль нижней трети панели
            int dustCount = Math.Max(40, (int)Math.Round(width * 0.22));
            for (int i = 0; i < dustCount; i++)
            {
                int cx = rng.Next(0, width);
                double u = rng.NextDouble();
                double biasBottom = u * u;
                int cy = height - 1 - (int)Math.Floor(biasBottom * Math.Min(height - 2, trayHeight * 0.34));
                if (cy < 0 || cy >= height)
                {
                    continue;
                }

                int alpha = rng.Next(45, 145);
                int pixel = PackPremultiplied(alpha, 245, 251, 255);
                frostPixels[cy * width + cx] = BlendPixelOver(frostPixels[cy * width + cx], pixel);

                if (rng.NextDouble() < 0.25 && cx + 1 < width)
                {
                    int side = PackPremultiplied(alpha / 2, 232, 244, 255);
                    frostPixels[cy * width + cx + 1] = BlendPixelOver(frostPixels[cy * width + cx + 1], side);
                }
            }
        }

        private void SeedFlakes()
        {
            flakes.Clear();

            int basePer1920 = 115;
            if (intensity == 0) basePer1920 = 55;
            else if (intensity == 2) basePer1920 = 215;

            double widthFactor = width / 1920.0;
            double heightFactor = (height > trayHeight + 6) ? 1.25 : 1.0;
            int targetCount = Math.Max(18, (int)Math.Round(basePer1920 * widthFactor * heightFactor));

            for (int i = 0; i < targetCount; i++)
            {
                Flake f = CreateFlake(true);
                flakes.Add(f);
            }
        }

        private Flake CreateFlake(bool randomY)
        {
            Flake f = new Flake();
            double roll = rng.NextDouble();
            double scale = spriteScale;

            if (roll < 0.50)
            {
                // Слой 0: мелкая снежная пыль
                f.SpriteIndex = rng.Next(0, 2);
                f.SpeedY = (14.0 + rng.NextDouble() * 12.0) * scale;
                f.WindX = (4.0 + rng.NextDouble() * 6.0) * scale;
                f.SwayAmp = (3.0 + rng.NextDouble() * 4.0) * scale;
                f.BaseAlpha = 0.40 + rng.NextDouble() * 0.34;
            }
            else if (roll < 0.85)
            {
                // Слой 1: средние мягкие снежинки
                f.SpriteIndex = rng.Next(2, 4);
                f.SpeedY = (21.0 + rng.NextDouble() * 15.0) * scale;
                f.WindX = (7.0 + rng.NextDouble() * 8.0) * scale;
                f.SwayAmp = (5.0 + rng.NextDouble() * 6.0) * scale;
                f.BaseAlpha = 0.56 + rng.NextDouble() * 0.32;
            }
            else
            {
                // Слой 2: крупные пушистые снежинки
                f.SpriteIndex = rng.Next(3, 5);
                f.SpeedY = (27.0 + rng.NextDouble() * 16.0) * scale;
                f.WindX = (10.0 + rng.NextDouble() * 9.0) * scale;
                f.SwayAmp = (6.0 + rng.NextDouble() * 8.0) * scale;
                f.BaseAlpha = 0.68 + rng.NextDouble() * 0.28;
            }

            f.X = rng.NextDouble() * width;
            f.Y = randomY ? rng.NextDouble() * height : -rng.NextDouble() * (8.0 * scale);
            f.SwayFreq = 1.2 + rng.NextDouble() * 1.8;
            f.Phase = rng.NextDouble() * Math.PI * 2.0;
            f.TwinkleFreq = 2.0 + rng.NextDouble() * 3.0;
            return f;
        }

        public void Step(double dt, bool showFrost)
        {
            if (framePixels == null || width <= 0 || height <= 0)
            {
                return;
            }

            elapsed += dt;

            if (showFrost && frostPixels != null)
            {
                Buffer.BlockCopy(frostPixels, 0, framePixels, 0, framePixels.Length * 4);
            }
            else
            {
                Array.Clear(framePixels, 0, framePixels.Length);
            }

            double topFadeHeight = Math.Max(8.0, height * 0.28);
            double bottomFadeStart = Math.Max(0.0, height - 6.0 * spriteScale);
            double bottomFadeEnd = height + 2.0 * spriteScale;

            for (int i = 0; i < flakes.Count; i++)
            {
                Flake f = flakes[i];
                f.Y += f.SpeedY * dt;
                f.X += (f.WindX + Math.Sin(elapsed * f.SwayFreq + f.Phase) * f.SwayAmp) * dt;

                if (f.X >= width)
                {
                    f.X -= width;
                }
                else if (f.X < 0.0)
                {
                    f.X += width;
                }

                if (f.Y > height + 5.0 * spriteScale)
                {
                    f = CreateFlake(false);
                }

                flakes[i] = f;

                double topFade = SmoothStep(0.0, topFadeHeight, f.Y);
                double bottomFade = 1.0 - SmoothStep(bottomFadeStart, bottomFadeEnd, f.Y);
                double twinkle = 0.84 + 0.16 * Math.Sin(elapsed * f.TwinkleFreq + f.Phase);
                double alphaMul = f.BaseAlpha * topFade * bottomFade * twinkle;

                if (alphaMul <= 0.01)
                {
                    continue;
                }

                DrawSprite(f.SpriteIndex, f.X, f.Y, alphaMul);
            }
        }

        private void DrawSprite(int spriteIdx, double cx, double cy, double alphaMul)
        {
            FlakeSprite sprite = sprites[spriteIdx];
            int half = sprite.Size / 2;
            int startX = (int)Math.Round(cx) - half;
            int startY = (int)Math.Round(cy) - half;

            int alphaScale = (int)Math.Round(alphaMul * 256.0);
            if (alphaScale <= 0) return;
            if (alphaScale > 256) alphaScale = 256;

            byte[] spAlphas = sprite.Alphas;
            int size = sprite.Size;
            int srBase = sprite.R;
            int sgBase = sprite.G;
            int sbBase = sprite.B;

            for (int sy = 0; sy < size; sy++)
            {
                int py = startY + sy;
                if (py < 0 || py >= height)
                {
                    continue;
                }

                int dstRow = py * width;
                int srcRow = sy * size;

                for (int sx = 0; sx < size; sx++)
                {
                    int px = startX + sx;
                    if (px < 0) px += width;
                    else if (px >= width) px -= width;

                    int baseA = spAlphas[srcRow + sx];
                    if (baseA == 0)
                    {
                        continue;
                    }

                    int sa = (baseA * alphaScale) >> 8;
                    if (sa <= 0)
                    {
                        continue;
                    }
                    if (sa > 255) sa = 255;

                    int sr = (srBase * sa + 127) / 255;
                    int sg = (sgBase * sa + 127) / 255;
                    int sb = (sbBase * sa + 127) / 255;
                    int srcPremul = (sa << 24) | (sr << 16) | (sg << 8) | sb;

                    int dstIdx = dstRow + px;
                    framePixels[dstIdx] = BlendPixelOver(framePixels[dstIdx], srcPremul);
                }
            }
        }

        private static double SmoothStep(double edge0, double edge1, double x)
        {
            if (edge1 <= edge0)
            {
                return x >= edge1 ? 1.0 : 0.0;
            }
            double t = (x - edge0) / (edge1 - edge0);
            if (t < 0.0) t = 0.0;
            if (t > 1.0) t = 1.0;
            return t * t * (3.0 - 2.0 * t);
        }

        private static int PackPremultiplied(int a, int r, int g, int b)
        {
            int pr = (r * a + 127) / 255;
            int pg = (g * a + 127) / 255;
            int pb = (b * a + 127) / 255;
            return (a << 24) | (pr << 16) | (pg << 8) | pb;
        }

        private static int BlendPixelOver(int dstPremul, int srcPremul)
        {
            if (dstPremul == 0)
            {
                return srcPremul;
            }

            int sa = (srcPremul >> 24) & 0xFF;
            if (sa == 255)
            {
                return srcPremul;
            }
            if (sa == 0)
            {
                return dstPremul;
            }

            int invSa = 255 - sa;
            int da = (dstPremul >> 24) & 0xFF;
            int dr = (dstPremul >> 16) & 0xFF;
            int dg = (dstPremul >> 8) & 0xFF;
            int db = dstPremul & 0xFF;

            int sr = (srcPremul >> 16) & 0xFF;
            int sg = (srcPremul >> 8) & 0xFF;
            int sb = srcPremul & 0xFF;

            int outA = sa + ((da * invSa + 127) / 255);
            int outR = sr + ((dr * invSa + 127) / 255);
            int outG = sg + ((dg * invSa + 127) / 255);
            int outB = sb + ((db * invSa + 127) / 255);

            if (outA > 255) outA = 255;
            if (outR > 255) outR = 255;
            if (outG > 255) outG = 255;
            if (outB > 255) outB = 255;

            return (outA << 24) | (outR << 16) | (outG << 8) | outB;
        }

        public void SavePreviewPng(string path, int sliceWidth, int scaleFactor)
        {
            int cropW = Math.Min(sliceWidth, width);
            int startX = Math.Max(0, (width - cropW) / 2);
            int outW = cropW * scaleFactor;
            int outH = height * scaleFactor;

            using (Bitmap bmp = new Bitmap(outW, outH, PixelFormat.Format32bppArgb))
            {
                for (int y = 0; y < height; y++)
                {
                    int row = y * width;
                    for (int x = 0; x < cropW; x++)
                    {
                        int p = framePixels[row + startX + x];
                        int sa = (p >> 24) & 0xFF;
                        int sr = (p >> 16) & 0xFF;
                        int sg = (p >> 8) & 0xFF;
                        int sb = p & 0xFF;

                        // Тёмный фон панели задач Windows 11 (#1b2029) для наглядной визуальной проверки
                        int bgR = 27;
                        int bgG = 32;
                        int bgB = 41;
                        int inv = 255 - sa;

                        int r = Math.Min(255, sr + ((bgR * inv + 127) / 255));
                        int g = Math.Min(255, sg + ((bgG * inv + 127) / 255));
                        int b = Math.Min(255, sb + ((bgB * inv + 127) / 255));

                        Color col = Color.FromArgb(255, r, g, b);
                        for (int dy = 0; dy < scaleFactor; dy++)
                        {
                            for (int dx = 0; dx < scaleFactor; dx++)
                            {
                                bmp.SetPixel(x * scaleFactor + dx, y * scaleFactor + dy, col);
                            }
                        }
                    }
                }

                bmp.Save(path, ImageFormat.Png);
            }
        }
    }

    internal sealed class SnowOverlayForm : Form
    {
        private readonly SnowRenderer renderer;
        private IntPtr memDc;
        private IntPtr hBitmap;
        private IntPtr oldBitmap;
        private IntPtr dibBitsPtr;
        private int dibWidth;
        private int dibHeight;
        private Rectangle targetBounds;
        private int trayHeight;
        private int intensity;
        private bool hasRenderedFirstFrame;

        public SnowOverlayForm(int seed)
        {
            renderer = new SnowRenderer(seed);
            intensity = 1;

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.None;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.Style = NativeMethods.WS_POPUP;
                cp.ExStyle |= NativeMethods.WS_EX_LAYERED
                    | NativeMethods.WS_EX_TRANSPARENT
                    | NativeMethods.WS_EX_TOOLWINDOW
                    | NativeMethods.WS_EX_TOPMOST
                    | NativeMethods.WS_EX_NOACTIVATE;
                return cp;
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
        }

        protected override void OnPaint(PaintEventArgs e)
        {
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == NativeMethods.WM_NCHITTEST)
            {
                m.Result = new IntPtr(NativeMethods.HTTRANSPARENT);
                return;
            }
            if (m.Msg == NativeMethods.WM_MOUSEACTIVATE)
            {
                m.Result = new IntPtr(NativeMethods.MA_NOACTIVATE);
                return;
            }

            base.WndProc(ref m);
        }

        public void SyncPlacement(Rectangle bounds, int currentTrayHeight, int currentIntensity, bool shouldBeVisible, bool showFrost)
        {
            if (bounds.Width <= 0 || bounds.Height <= 0)
            {
                if (Visible)
                {
                    Visible = false;
                }
                return;
            }

            bool boundsChanged = (bounds != targetBounds);
            targetBounds = bounds;
            trayHeight = currentTrayHeight;
            intensity = currentIntensity;

            if (!IsHandleCreated)
            {
                Bounds = bounds;
                CreateHandle();
            }
            else if (boundsChanged)
            {
                Bounds = bounds;
            }

            EnsureDib(bounds.Width, bounds.Height);
            renderer.Configure(bounds.Width, bounds.Height, trayHeight, intensity);

            if (!shouldBeVisible)
            {
                if (Visible)
                {
                    Visible = false;
                }
                return;
            }

            if (boundsChanged || !hasRenderedFirstFrame)
            {
                RenderFrame(0.016, showFrost);
                hasRenderedFirstFrame = true;
            }

            if (!Visible)
            {
                Visible = true;
            }

            if (boundsChanged)
            {
                NativeMethods.SetWindowPos(
                    Handle,
                    NativeMethods.HWND_TOPMOST,
                    bounds.Left,
                    bounds.Top,
                    bounds.Width,
                    bounds.Height,
                    NativeMethods.SWP_NOACTIVATE | NativeMethods.SWP_NOOWNERZORDER);
            }
        }

        public void RenderFrame(double dt, bool showFrost)
        {
            if (!IsHandleCreated || dibBitsPtr == IntPtr.Zero || memDc == IntPtr.Zero)
            {
                return;
            }
            if (dibWidth <= 0 || dibHeight <= 0)
            {
                return;
            }

            renderer.Step(dt, showFrost);
            int[] pixels = renderer.FramePixels;
            if (pixels == null || pixels.Length != dibWidth * dibHeight)
            {
                return;
            }

            Marshal.Copy(pixels, 0, dibBitsPtr, pixels.Length);

            IntPtr screenDc = NativeMethods.GetDC(IntPtr.Zero);
            try
            {
                NativeMethods.POINT ptDst = new NativeMethods.POINT(targetBounds.Left, targetBounds.Top);
                NativeMethods.SIZE size = new NativeMethods.SIZE(dibWidth, dibHeight);
                NativeMethods.POINT ptSrc = new NativeMethods.POINT(0, 0);
                NativeMethods.BLENDFUNCTION blend = new NativeMethods.BLENDFUNCTION();
                blend.BlendOp = NativeMethods.AC_SRC_OVER;
                blend.BlendFlags = 0;
                blend.SourceConstantAlpha = 255;
                blend.AlphaFormat = NativeMethods.AC_SRC_ALPHA;

                NativeMethods.UpdateLayeredWindow(
                    Handle,
                    screenDc,
                    ref ptDst,
                    ref size,
                    memDc,
                    ref ptSrc,
                    0,
                    ref blend,
                    NativeMethods.ULW_ALPHA);
            }
            finally
            {
                NativeMethods.ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        public void EnsureAboveTaskbar(IntPtr taskbarHwnd)
        {
            if (!IsHandleCreated || !Visible || taskbarHwnd == IntPtr.Zero)
            {
                return;
            }

            // Проверяем до 60 окон выше нашего оверлея: поднимаемся в TOPMOST только если панель задач оказалась выше
            IntPtr cursor = Handle;
            bool taskbarIsAbove = false;
            for (int step = 0; step < 60; step++)
            {
                cursor = NativeMethods.GetWindow(cursor, NativeMethods.GW_HWNDPREV);
                if (cursor == IntPtr.Zero)
                {
                    break;
                }
                if (cursor == taskbarHwnd)
                {
                    taskbarIsAbove = true;
                    break;
                }
            }

            if (taskbarIsAbove)
            {
                NativeMethods.SetWindowPos(
                    Handle,
                    NativeMethods.HWND_TOPMOST,
                    0,
                    0,
                    0,
                    0,
                    NativeMethods.SWP_NOMOVE | NativeMethods.SWP_NOSIZE | NativeMethods.SWP_NOACTIVATE | NativeMethods.SWP_NOOWNERZORDER);
            }
        }

        private void EnsureDib(int w, int h)
        {
            if (memDc != IntPtr.Zero && dibWidth == w && dibHeight == h)
            {
                return;
            }

            ReleaseDib();

            IntPtr screenDc = NativeMethods.GetDC(IntPtr.Zero);
            try
            {
                memDc = NativeMethods.CreateCompatibleDC(screenDc);
                NativeMethods.BITMAPINFO bmi = new NativeMethods.BITMAPINFO();
                bmi.bmiHeader.biSize = Marshal.SizeOf(typeof(NativeMethods.BITMAPINFOHEADER));
                bmi.bmiHeader.biWidth = w;
                bmi.bmiHeader.biHeight = -h; // Top-down DIB
                bmi.bmiHeader.biPlanes = 1;
                bmi.bmiHeader.biBitCount = 32;
                bmi.bmiHeader.biCompression = NativeMethods.BI_RGB;

                IntPtr bits;
                hBitmap = NativeMethods.CreateDIBSection(screenDc, ref bmi, NativeMethods.DIB_RGB_COLORS, out bits, IntPtr.Zero, 0);
                if (hBitmap != IntPtr.Zero)
                {
                    dibBitsPtr = bits;
                    oldBitmap = NativeMethods.SelectObject(memDc, hBitmap);
                    dibWidth = w;
                    dibHeight = h;
                }
            }
            finally
            {
                NativeMethods.ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        private void ReleaseDib()
        {
            if (memDc != IntPtr.Zero)
            {
                if (oldBitmap != IntPtr.Zero)
                {
                    NativeMethods.SelectObject(memDc, oldBitmap);
                    oldBitmap = IntPtr.Zero;
                }
                if (hBitmap != IntPtr.Zero)
                {
                    NativeMethods.DeleteObject(hBitmap);
                    hBitmap = IntPtr.Zero;
                }
                NativeMethods.DeleteDC(memDc);
                memDc = IntPtr.Zero;
            }

            dibBitsPtr = IntPtr.Zero;
            dibWidth = 0;
            dibHeight = 0;
        }

        protected override void Dispose(bool disposing)
        {
            ReleaseDib();
            base.Dispose(disposing);
        }
    }

    internal sealed class SnowAppContext : ApplicationContext
    {
        private readonly string baseDir;
        private readonly AppSettings settings;
        private readonly NotifyIcon trayIcon;
        private readonly Icon trayCustomIcon;
        private readonly System.Windows.Forms.Timer animTimer;
        private readonly System.Windows.Forms.Timer syncTimer;
        private readonly Stopwatch stopwatch;
        private readonly Dictionary<IntPtr, SnowOverlayForm> overlays;
        private readonly ToolStripMenuItem itemEnabled;
        private readonly ToolStripMenuItem itemFrost;
        private readonly ToolStripMenuItem itemZoneOnly;
        private readonly ToolStripMenuItem itemZoneAbove;
        private readonly ToolStripMenuItem itemLight;
        private readonly ToolStripMenuItem itemMedium;
        private readonly ToolStripMenuItem itemHeavy;
        private readonly ToolStripMenuItem itemAutostart;

        private bool loggedStatus;

        public SnowAppContext()
        {
            baseDir = AppDomain.CurrentDomain.BaseDirectory;
            settings = AppSettings.Load(Path.Combine(baseDir, "settings.ini"));
            overlays = new Dictionary<IntPtr, SnowOverlayForm>();
            stopwatch = Stopwatch.StartNew();

            trayCustomIcon = CreateSnowflakeIcon();

            ContextMenuStrip menu = new ContextMenuStrip();

            itemEnabled = new ToolStripMenuItem("Снег включён");
            itemEnabled.CheckOnClick = true;
            itemEnabled.Click += new EventHandler(OnToggleEnabled);

            itemFrost = new ToolStripMenuItem("Иней и снег снизу");
            itemFrost.CheckOnClick = true;
            itemFrost.Click += new EventHandler(OnToggleFrost);

            ToolStripMenuItem itemZone = new ToolStripMenuItem("Зона эффекта");
            itemZoneOnly = new ToolStripMenuItem("Только панель задач");
            itemZoneOnly.Click += new EventHandler(OnSelectZoneOnly);
            itemZoneAbove = new ToolStripMenuItem("Панель задач + чуть выше");
            itemZoneAbove.Click += new EventHandler(OnSelectZoneAbove);
            itemZone.DropDownItems.Add(itemZoneOnly);
            itemZone.DropDownItems.Add(itemZoneAbove);

            ToolStripMenuItem itemIntensity = new ToolStripMenuItem("Интенсивность");
            itemLight = new ToolStripMenuItem("Лёгкий");
            itemLight.Click += new EventHandler(OnSelectIntensityLight);
            itemMedium = new ToolStripMenuItem("Средний");
            itemMedium.Click += new EventHandler(OnSelectIntensityMedium);
            itemHeavy = new ToolStripMenuItem("Снегопад");
            itemHeavy.Click += new EventHandler(OnSelectIntensityHeavy);
            itemIntensity.DropDownItems.Add(itemLight);
            itemIntensity.DropDownItems.Add(itemMedium);
            itemIntensity.DropDownItems.Add(itemHeavy);

            itemAutostart = new ToolStripMenuItem("Автозапуск с Windows");
            itemAutostart.CheckOnClick = true;
            itemAutostart.Click += new EventHandler(OnToggleAutostart);

            ToolStripMenuItem itemExit = new ToolStripMenuItem("Выход");
            itemExit.Click += new EventHandler(OnExitClick);

            menu.Items.Add(itemEnabled);
            menu.Items.Add(itemFrost);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemZone);
            menu.Items.Add(itemIntensity);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemAutostart);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemExit);

            trayIcon = new NotifyIcon();
            trayIcon.Icon = trayCustomIcon;
            trayIcon.Text = "Снег на панели задач";
            trayIcon.ContextMenuStrip = menu;
            trayIcon.DoubleClick += new EventHandler(OnTrayDoubleClick);
            trayIcon.Visible = true;

            RefreshMenuChecks();

            animTimer = new System.Windows.Forms.Timer();
            animTimer.Interval = 16;
            animTimer.Tick += new EventHandler(OnAnimTick);

            syncTimer = new System.Windows.Forms.Timer();
            syncTimer.Interval = 250;
            syncTimer.Tick += new EventHandler(OnSyncTick);

            SyncTaskbars();
            animTimer.Start();
            syncTimer.Start();
        }

        private void RefreshMenuChecks()
        {
            itemEnabled.Checked = settings.Enabled;
            itemFrost.Checked = settings.ShowFrost;
            itemZoneOnly.Checked = (settings.ZoneMode == 0);
            itemZoneAbove.Checked = (settings.ZoneMode == 1);
            itemLight.Checked = (settings.Intensity == 0);
            itemMedium.Checked = (settings.Intensity == 1);
            itemHeavy.Checked = (settings.Intensity == 2);
            itemAutostart.Checked = AppSettings.IsAutostartEnabled();
        }

        private void OnTrayDoubleClick(object sender, EventArgs e)
        {
            settings.Enabled = !settings.Enabled;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnToggleEnabled(object sender, EventArgs e)
        {
            settings.Enabled = itemEnabled.Checked;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnToggleFrost(object sender, EventArgs e)
        {
            settings.ShowFrost = itemFrost.Checked;
            settings.Save();
            RefreshMenuChecks();
            RenderAllOnce();
        }

        private void OnSelectZoneOnly(object sender, EventArgs e)
        {
            settings.ZoneMode = 0;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnSelectZoneAbove(object sender, EventArgs e)
        {
            settings.ZoneMode = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnSelectIntensityLight(object sender, EventArgs e)
        {
            settings.Intensity = 0;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnSelectIntensityMedium(object sender, EventArgs e)
        {
            settings.Intensity = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnSelectIntensityHeavy(object sender, EventArgs e)
        {
            settings.Intensity = 2;
            settings.Save();
            RefreshMenuChecks();
            SyncTaskbars();
        }

        private void OnToggleAutostart(object sender, EventArgs e)
        {
            AppSettings.SetAutostart(itemAutostart.Checked);
            RefreshMenuChecks();
        }

        private void OnExitClick(object sender, EventArgs e)
        {
            ExitThread();
        }

        private void OnAnimTick(object sender, EventArgs e)
        {
            if (!settings.Enabled)
            {
                return;
            }

            double dt = stopwatch.Elapsed.TotalSeconds;
            stopwatch.Restart();
            if (dt <= 0.0) dt = 0.016;
            if (dt > 0.05) dt = 0.05;

            foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
            {
                if (kv.Value.Visible)
                {
                    kv.Value.RenderFrame(dt, settings.ShowFrost);
                }
            }
        }

        private void RenderAllOnce()
        {
            foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
            {
                if (kv.Value.Visible)
                {
                    kv.Value.RenderFrame(0.016, settings.ShowFrost);
                }
            }
        }

        private void OnSyncTick(object sender, EventArgs e)
        {
            SyncTaskbars();
        }

        private void SyncTaskbars()
        {
            List<IntPtr> taskbars = FindAllTaskbarWindows();
            HashSet<IntPtr> alive = new HashSet<IntPtr>(taskbars);

            List<IntPtr> toRemove = new List<IntPtr>();
            foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
            {
                if (!alive.Contains(kv.Key))
                {
                    toRemove.Add(kv.Key);
                }
            }
            for (int i = 0; i < toRemove.Count; i++)
            {
                IntPtr h = toRemove[i];
                overlays[h].Dispose();
                overlays.Remove(h);
            }

            bool globalFullscreen = IsGlobalFullscreenActive();
            IntPtr fgHwnd = NativeMethods.GetForegroundWindow();
            string fgClass = GetWindowClassName(fgHwnd);
            NativeMethods.RECT fgRect = new NativeMethods.RECT();
            bool hasFgRect = (fgHwnd != IntPtr.Zero) && NativeMethods.GetWindowRect(fgHwnd, out fgRect);

            StringBuilder logBuf = new StringBuilder();
            if (!loggedStatus)
            {
                logBuf.AppendLine(string.Format("Timestamp={0:O}", DateTime.Now));
                logBuf.AppendLine(string.Format("TaskbarsFound={0}", taskbars.Count));
            }

            for (int i = 0; i < taskbars.Count; i++)
            {
                IntPtr trayHwnd = taskbars[i];
                NativeMethods.RECT trayRect;
                bool okRect = NativeMethods.GetWindowRect(trayHwnd, out trayRect);
                bool trayVisible = NativeMethods.IsWindowVisible(trayHwnd);

                IntPtr hMon = NativeMethods.MonitorFromWindow(trayHwnd, NativeMethods.MONITOR_DEFAULTTONEAREST);
                NativeMethods.MONITORINFO monInfo = new NativeMethods.MONITORINFO();
                monInfo.cbSize = Marshal.SizeOf(typeof(NativeMethods.MONITORINFO));
                bool okMon = (hMon != IntPtr.Zero) && NativeMethods.GetMonitorInfo(hMon, ref monInfo);

                Rectangle overlayBounds = Rectangle.Empty;
                int trayH = 48;
                bool shouldShow = false;

                if (okRect && trayRect.Width > 0 && trayRect.Height > 0)
                {
                    trayH = trayRect.Height;
                    Rectangle rTray = new Rectangle(trayRect.Left, trayRect.Top, trayRect.Width, trayRect.Height);
                    overlayBounds = rTray;

                    if (settings.ZoneMode == 1)
                    {
                        int extra = Math.Max(28, (int)Math.Round(trayRect.Height * 0.75));
                        if (okMon)
                        {
                            // Если панель задач снизу (стандартно для Windows 11), расширяем вверх
                            if (trayRect.Top > monInfo.rcMonitor.Top + (monInfo.rcMonitor.Height / 2))
                            {
                                overlayBounds = new Rectangle(trayRect.Left, trayRect.Top - extra, trayRect.Width, trayRect.Height + extra);
                            }
                            else if (trayRect.Bottom < monInfo.rcMonitor.Top + (monInfo.rcMonitor.Height / 2))
                            {
                                overlayBounds = new Rectangle(trayRect.Left, trayRect.Top, trayRect.Width, trayRect.Height + extra);
                            }
                        }
                        else
                        {
                            overlayBounds = new Rectangle(trayRect.Left, trayRect.Top - extra, trayRect.Width, trayRect.Height + extra);
                        }
                    }

                    bool onScreen = !okMon || IntersectsMonitor(rTray, monInfo.rcMonitor);
                    bool monitorCoveredByFullscreen = hasFgRect && okMon && IsFullscreenWindowOnMonitor(fgHwnd, fgClass, fgRect, monInfo.rcMonitor);

                    shouldShow = settings.Enabled && trayVisible && onScreen && !globalFullscreen && !monitorCoveredByFullscreen;

                    if (!loggedStatus)
                    {
                        logBuf.AppendLine(string.Format(
                            "Taskbar[{0}]={1}x{2} at ({3},{4}) Visible={5}",
                            i, trayRect.Width, trayRect.Height, trayRect.Left, trayRect.Top, trayVisible));
                    }
                }
                else if (!loggedStatus)
                {
                    logBuf.AppendLine(string.Format("Taskbar[{0}]=GetWindowRect_Failed", i));
                }

                SnowOverlayForm form;
                if (!overlays.TryGetValue(trayHwnd, out form))
                {
                    form = new SnowOverlayForm(Environment.TickCount + i * 7919);
                    overlays[trayHwnd] = form;
                }

                form.SyncPlacement(overlayBounds, trayH, settings.Intensity, shouldShow, settings.ShowFrost);
                if (shouldShow)
                {
                    form.EnsureAboveTaskbar(trayHwnd);
                }
            }

            if (!loggedStatus)
            {
                loggedStatus = true;
                logBuf.AppendLine("Started OK");
                WriteStatusLog(logBuf.ToString());
            }
        }

        private void WriteStatusLog(string text)
        {
            try
            {
                File.WriteAllText(Path.Combine(baseDir, "status.log"), text, Encoding.UTF8);
            }
            catch
            {
            }
        }

        private static bool IntersectsMonitor(Rectangle r, NativeMethods.RECT mon)
        {
            Rectangle m = new Rectangle(mon.Left, mon.Top, mon.Width, mon.Height);
            Rectangle inter = Rectangle.Intersect(r, m);
            return inter.Width >= 8 && inter.Height >= 8;
        }

        private static bool IsGlobalFullscreenActive()
        {
            try
            {
                int state;
                if (NativeMethods.SHQueryUserNotificationState(out state) == 0)
                {
                    // QUNS_RUNNING_D3D_FULL_SCREEN = 3, QUNS_PRESENTATION_MODE = 4
                    return state == 3 || state == 4;
                }
            }
            catch
            {
            }
            return false;
        }

        private static bool IsFullscreenWindowOnMonitor(IntPtr fgHwnd, string fgClass, NativeMethods.RECT fgRect, NativeMethods.RECT mon)
        {
            if (fgHwnd == IntPtr.Zero)
            {
                return false;
            }
            if (fgClass == "Progman" || fgClass == "WorkerW" || fgClass == "Shell_TrayWnd" || fgClass == "Shell_SecondaryTrayWnd")
            {
                return false;
            }

            return fgRect.Left <= mon.Left + 2
                && fgRect.Top <= mon.Top + 2
                && fgRect.Right >= mon.Right - 2
                && fgRect.Bottom >= mon.Bottom - 2;
        }

        private static string GetWindowClassName(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero)
            {
                return string.Empty;
            }

            StringBuilder sb = new StringBuilder(128);
            NativeMethods.GetClassName(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        private static List<IntPtr> FindAllTaskbarWindows()
        {
            List<IntPtr> result = new List<IntPtr>();
            IntPtr primary = NativeMethods.FindWindow("Shell_TrayWnd", null);
            if (primary != IntPtr.Zero)
            {
                result.Add(primary);
            }

            NativeMethods.EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
            {
                string cls = GetWindowClassName(hWnd);
                if (cls == "Shell_SecondaryTrayWnd" && !result.Contains(hWnd))
                {
                    result.Add(hWnd);
                }
                return true;
            }, IntPtr.Zero);

            return result;
        }

        private static Icon CreateSnowflakeIcon()
        {
            using (Bitmap bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (SolidBrush bgBrush = new SolidBrush(Color.FromArgb(235, 32, 64, 112)))
                {
                    g.FillEllipse(bgBrush, 1, 1, 30, 30);
                }

                using (Pen borderPen = new Pen(Color.FromArgb(180, 175, 220, 255), 1.4f))
                {
                    g.DrawEllipse(borderPen, 1.5f, 1.5f, 29f, 29f);
                }

                using (Pen flakePen = new Pen(Color.White, 1.9f))
                {
                    flakePen.StartCap = LineCap.Round;
                    flakePen.EndCap = LineCap.Round;

                    float cx = 16f;
                    float cy = 16f;
                    float armLen = 10.2f;

                    for (int i = 0; i < 6; i++)
                    {
                        double angle = i * Math.PI / 3.0;
                        float cos = (float)Math.Cos(angle);
                        float sin = (float)Math.Sin(angle);

                        float ex = cx + cos * armLen;
                        float ey = cy + sin * armLen;
                        g.DrawLine(flakePen, cx, cy, ex, ey);

                        float bx = cx + cos * 6.0f;
                        float by = cy + sin * 6.0f;
                        double a1 = angle + Math.PI / 5.0;
                        double a2 = angle - Math.PI / 5.0;

                        g.DrawLine(flakePen, bx, by, bx + (float)Math.Cos(a1) * 3.2f, by + (float)Math.Sin(a1) * 3.2f);
                        g.DrawLine(flakePen, bx, by, bx + (float)Math.Cos(a2) * 3.2f, by + (float)Math.Sin(a2) * 3.2f);
                    }
                }

                IntPtr hIcon = bmp.GetHicon();
                try
                {
                    using (Icon temp = Icon.FromHandle(hIcon))
                    {
                        return (Icon)temp.Clone();
                    }
                }
                finally
                {
                    NativeMethods.DestroyIcon(hIcon);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                animTimer.Stop();
                syncTimer.Stop();
                animTimer.Dispose();
                syncTimer.Dispose();

                foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
                {
                    kv.Value.Dispose();
                }
                overlays.Clear();

                trayIcon.Visible = false;
                trayIcon.Dispose();
                trayCustomIcon.Dispose();
            }

            base.Dispose(disposing);
        }
    }

    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            NativeMethods.EnablePerMonitorDpiAwareness();

            for (int i = 0; i < args.Length; i++)
            {
                if (string.Equals(args[i], "--self-test", StringComparison.OrdinalIgnoreCase))
                {
                    return RunSelfTest();
                }
            }

            bool createdNew;
            using (Mutex mutex = new Mutex(true, @"Local\TaskbarSnowOverlay_SingleInstance", out createdNew))
            {
                if (!createdNew)
                {
                    return 0;
                }

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                try
                {
                    using (SnowAppContext context = new SnowAppContext())
                    {
                        Application.Run(context);
                    }
                    return 0;
                }
                catch (Exception ex)
                {
                    try
                    {
                        string logPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "status.log");
                        File.WriteAllText(logPath, "ERROR: " + ex.ToString(), Encoding.UTF8);
                    }
                    catch
                    {
                    }
                    return 1;
                }
            }
        }

        private static int RunSelfTest()
        {
            const int w = 1920;
            const int h = 48;

            SnowRenderer renderer = new SnowRenderer(12345);
            renderer.Configure(w, h, h, 1);

            for (int step = 0; step < 60; step++)
            {
                renderer.Step(0.033, true);
            }

            int[] px = renderer.FramePixels;
            int topMaxAlpha = 0;
            int midNonZero = 0;
            int bottomFrostNonZero = 0;
            int bottomMinAlpha = 255;

            for (int x = 0; x < w; x++)
            {
                int topA = (px[x] >> 24) & 0xFF;
                if (topA > topMaxAlpha) topMaxAlpha = topA;

                int botA = (px[(h - 1) * w + x] >> 24) & 0xFF;
                if (botA > 0) bottomFrostNonZero++;
                if (botA < bottomMinAlpha) bottomMinAlpha = botA;
            }

            for (int y = 6; y < h - 10; y++)
            {
                int row = y * w;
                for (int x = 0; x < w; x++)
                {
                    int a = (px[row + x] >> 24) & 0xFF;
                    if (a > 0) midNonZero++;
                }
            }

            string previewPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "preview.png");
            renderer.SavePreviewPng(previewPath, 520, 2);

            string summary = string.Format(
                "SelfTest: topMaxAlpha={0}, midSnowPixels={1}, bottomFrostCoverage={2}/{3}, bottomMinAlpha={4}, preview={5}",
                topMaxAlpha, midNonZero, bottomFrostNonZero, w, bottomMinAlpha, previewPath);

            try
            {
                Console.WriteLine(summary);
                File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest.log"), summary, Encoding.UTF8);
            }
            catch
            {
            }

            bool ok = (topMaxAlpha <= 25) && (midNonZero >= 40) && (bottomFrostNonZero == w);
            return ok ? 0 : 1;
        }
    }
}
