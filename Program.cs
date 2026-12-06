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

    internal static class PixelUtil
    {
        public static double SmoothStep(double edge0, double edge1, double x)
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

        public static int PackPremultiplied(int a, int r, int g, int b)
        {
            if (a <= 0) return 0;
            if (a > 255) a = 255;
            int pr = (r * a + 127) / 255;
            int pg = (g * a + 127) / 255;
            int pb = (b * a + 127) / 255;
            return (a << 24) | (pr << 16) | (pg << 8) | pb;
        }

        public static int BlendPixelOver(int dstPremul, int srcPremul)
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

        public static void SaveCompositePng(string path, int[] pixels, int width, int height, int cropX, int cropY, int cropW, int cropH, int scaleFactor, Color bgColor)
        {
            int cw = Math.Min(cropW, width - cropX);
            int ch = Math.Min(cropH, height - cropY);
            if (cw <= 0 || ch <= 0)
            {
                return;
            }

            using (Bitmap bmp = new Bitmap(cw * scaleFactor, ch * scaleFactor, PixelFormat.Format32bppArgb))
            {
                for (int y = 0; y < ch; y++)
                {
                    int row = (cropY + y) * width;
                    for (int x = 0; x < cw; x++)
                    {
                        int p = pixels[row + cropX + x];
                        int sa = (p >> 24) & 0xFF;
                        int sr = (p >> 16) & 0xFF;
                        int sg = (p >> 8) & 0xFF;
                        int sb = p & 0xFF;
                        int inv = 255 - sa;

                        int r = Math.Min(255, sr + ((bgColor.R * inv + 127) / 255));
                        int g = Math.Min(255, sg + ((bgColor.G * inv + 127) / 255));
                        int b = Math.Min(255, sb + ((bgColor.B * inv + 127) / 255));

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

    internal sealed class AppSettings
    {
        private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string RunValueName = "TaskbarSnow";

        public bool Enabled;
        public bool ShowFrost;
        public int ZoneMode;      // 0 = Только панель задач, 1 = Панель задач + чуть выше
        public int Intensity;     // 0 = Лёгкий, 1 = Средний, 2 = Снегопад
        public int GarlandMode;      // 0 = Выключена, 1 = На панели задач, 2 = Сверху экрана, 3 = Рамка по краям экрана
        public int GarlandStyle;     // 0 = Тёплая золотая, 1 = Разноцветная
        public int GarlandAnimation; // 0 = Плавное переливание, 1 = Мигание (через одну), 2 = Бегущие огни, 3 = Искрящееся мерцание, 4 = Постоянный свет

        private readonly string filePath;

        public AppSettings(string path)
        {
            filePath = path;
            Enabled = true;
            ShowFrost = true;
            ZoneMode = 0;
            Intensity = 1;
            GarlandMode = 1;
            GarlandStyle = 0;
            GarlandAnimation = 1;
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
                    else if (key == "GarlandMode")
                    {
                        int n;
                        if (int.TryParse(val, out n) && n >= 0 && n <= 3)
                        {
                            settings.GarlandMode = n;
                        }
                    }
                    else if (key == "GarlandStyle")
                    {
                        int n;
                        if (int.TryParse(val, out n) && (n == 0 || n == 1))
                        {
                            settings.GarlandStyle = n;
                        }
                    }
                    else if (key == "GarlandAnimation")
                    {
                        int n;
                        if (int.TryParse(val, out n) && n >= 0 && n <= 4)
                        {
                            settings.GarlandAnimation = n;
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
                sb.AppendLine("GarlandMode=" + GarlandMode.ToString());
                sb.AppendLine("GarlandStyle=" + GarlandStyle.ToString());
                sb.AppendLine("GarlandAnimation=" + GarlandAnimation.ToString());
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
                        double coverage = PixelUtil.SmoothStep(-1.0, 1.0, edgePos);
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

                    double snowMix = Math.Min(1.0, driftAlpha / 120.0);
                    int r = (int)Math.Round(218 + (248 - 218) * snowMix);
                    int g = (int)Math.Round(236 + (252 - 236) * snowMix);
                    int b = 255;

                    frostPixels[rowOffset + x] = PixelUtil.PackPremultiplied(a, r, g, b);
                }
            }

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
                int pixel = PixelUtil.PackPremultiplied(alpha, 245, 251, 255);
                frostPixels[cy * width + cx] = PixelUtil.BlendPixelOver(frostPixels[cy * width + cx], pixel);

                if (rng.NextDouble() < 0.25 && cx + 1 < width)
                {
                    int side = PixelUtil.PackPremultiplied(alpha / 2, 232, 244, 255);
                    frostPixels[cy * width + cx + 1] = PixelUtil.BlendPixelOver(frostPixels[cy * width + cx + 1], side);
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
                f.SpriteIndex = rng.Next(0, 2);
                f.SpeedY = (14.0 + rng.NextDouble() * 12.0) * scale;
                f.WindX = (4.0 + rng.NextDouble() * 6.0) * scale;
                f.SwayAmp = (3.0 + rng.NextDouble() * 4.0) * scale;
                f.BaseAlpha = 0.40 + rng.NextDouble() * 0.34;
            }
            else if (roll < 0.85)
            {
                f.SpriteIndex = rng.Next(2, 4);
                f.SpeedY = (21.0 + rng.NextDouble() * 15.0) * scale;
                f.WindX = (7.0 + rng.NextDouble() * 8.0) * scale;
                f.SwayAmp = (5.0 + rng.NextDouble() * 6.0) * scale;
                f.BaseAlpha = 0.56 + rng.NextDouble() * 0.32;
            }
            else
            {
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

        public void ClearFrame()
        {
            if (framePixels != null)
            {
                Array.Clear(framePixels, 0, framePixels.Length);
            }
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

                double topFade = PixelUtil.SmoothStep(0.0, topFadeHeight, f.Y);
                double bottomFade = 1.0 - PixelUtil.SmoothStep(bottomFadeStart, bottomFadeEnd, f.Y);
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
                    framePixels[dstIdx] = PixelUtil.BlendPixelOver(framePixels[dstIdx], srcPremul);
                }
            }
        }
    }

    internal enum GarlandEdge
    {
        Top = 0,
        Bottom = 1,
        Left = 2,
        Right = 3
    }

    internal sealed class GarlandRenderer
    {
        private struct WireDot
        {
            public int Index;
            public int PremulPixel;
        }

        private struct Bulb
        {
            public double X;
            public double Y;
            public byte R;
            public byte G;
            public byte B;
            public byte CoreR;
            public byte CoreG;
            public byte CoreB;
            public double Speed;
            public double Phase;
        }

        private sealed class RadialMask
        {
            public readonly int Size;
            public readonly byte[] Alphas;

            public RadialMask(int size, double sigma, double power)
            {
                Size = size;
                Alphas = new byte[size * size];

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
                        double gaussian = Math.Exp(-(dist * dist) / (2.0 * sigma * sigma));
                        double val = Math.Pow(gaussian * edgeFade, power);
                        int a = (int)Math.Round(val * 255.0);
                        if (a < 0) a = 0;
                        if (a > 255) a = 255;
                        Alphas[y * size + x] = (byte)a;
                    }
                }
            }
        }

        private readonly Random rng;
        private readonly List<WireDot> wireDots;
        private readonly List<Bulb> bulbs;

        private RadialMask haloMask;
        private RadialMask coreMask;

        private int width;
        private int height;
        private GarlandEdge edge;
        private bool compact;
        private int style;
        private double scale;
        private int yOffset;

        public GarlandRenderer(int seed)
        {
            rng = new Random(seed);
            wireDots = new List<WireDot>();
            bulbs = new List<Bulb>();
            scale = 1.0;
        }

        public void Configure(int newWidth, int newHeight, GarlandEdge newEdge, bool isCompact, int newStyle, double newScale, int newYOffset)
        {
            if (newWidth < 1) newWidth = 1;
            if (newHeight < 1) newHeight = 1;
            if (newScale < 0.75) newScale = 0.75;
            if (newScale > 2.4) newScale = 2.4;

            if (newWidth == width
                && newHeight == height
                && newEdge == edge
                && isCompact == compact
                && newStyle == style
                && Math.Abs(newScale - scale) < 0.02
                && newYOffset == yOffset
                && haloMask != null)
            {
                return;
            }

            width = newWidth;
            height = newHeight;
            edge = newEdge;
            compact = isCompact;
            style = newStyle;
            scale = newScale;
            yOffset = newYOffset;

            BuildMasks();
            BuildStrandGeometry();
        }

        private void BuildMasks()
        {
            int haloSize = (int)Math.Round((compact ? 17.0 : 23.0) * scale);
            if (haloSize % 2 == 0) haloSize++;
            if (haloSize < 9) haloSize = 9;
            double haloSigma = (compact ? 3.2 : 4.6) * scale;
            haloMask = new RadialMask(haloSize, haloSigma, 1.0);

            int coreSize = (int)Math.Round((compact ? 5.0 : 7.0) * scale);
            if (coreSize % 2 == 0) coreSize++;
            if (coreSize < 3) coreSize = 3;
            double coreSigma = (compact ? 1.15 : 1.65) * scale;
            coreMask = new RadialMask(coreSize, coreSigma, 0.75);
        }

        private void BuildStrandGeometry()
        {
            wireDots.Clear();
            bulbs.Clear();

            bool horizontal = (edge == GarlandEdge.Top || edge == GarlandEdge.Bottom);
            int spanLen = horizontal ? width : height;
            if (spanLen < 12)
            {
                return;
            }

            double festoonSpan = (compact ? 108.0 : 124.0) * scale;
            double sag = (compact ? 6.2 : 10.5) * scale;
            double bulbSpacing = (compact ? 34.0 : 40.0) * scale;
            double bulbDrop = (compact ? 2.4 : 3.4) * scale;

            Dictionary<int, int> wireAlphaMap = new Dictionary<int, int>();

            double prevX = 0.0;
            double prevY = 0.0;
            bool hasPrev = false;

            int samples = Math.Max(4, spanLen * 2);
            for (int s = 0; s <= samples; s++)
            {
                double tAlong = (s / (double)samples) * (spanLen - 1);
                double arcT = (tAlong % festoonSpan) / festoonSpan;
                double arcSag = 4.0 * arcT * (1.0 - arcT) * sag;

                double px;
                double py;
                if (edge == GarlandEdge.Top)
                {
                    px = tAlong;
                    py = yOffset + 1.2 * scale + arcSag;
                }
                else if (edge == GarlandEdge.Bottom)
                {
                    px = tAlong;
                    py = (height - 1.5 * scale) - arcSag;
                }
                else if (edge == GarlandEdge.Left)
                {
                    px = 1.2 * scale + arcSag;
                    py = tAlong;
                }
                else
                {
                    px = (width - 1.5 * scale) - arcSag;
                    py = tAlong;
                }

                if (hasPrev)
                {
                    RasterizeWireSegment(wireAlphaMap, prevX, prevY, px, py, 0.78 * scale, 165);
                }

                prevX = px;
                prevY = py;
                hasPrev = true;
            }

            int bulbCount = Math.Max(1, (int)Math.Floor((spanLen - bulbSpacing * 0.5) / bulbSpacing));
            double startOffset = (spanLen - (bulbCount - 1) * bulbSpacing) * 0.5;

            for (int i = 0; i < bulbCount; i++)
            {
                double tAlong = startOffset + i * bulbSpacing;
                if (tAlong < 4.0 * scale || tAlong > spanLen - 4.0 * scale)
                {
                    continue;
                }

                double arcT = (tAlong % festoonSpan) / festoonSpan;
                double arcSag = 4.0 * arcT * (1.0 - arcT) * sag;

                double wireX;
                double wireY;
                double bx;
                double by;

                if (edge == GarlandEdge.Top)
                {
                    wireX = tAlong;
                    wireY = yOffset + 1.2 * scale + arcSag;
                    bx = wireX;
                    by = wireY + bulbDrop;
                }
                else if (edge == GarlandEdge.Bottom)
                {
                    wireX = tAlong;
                    wireY = (height - 1.5 * scale) - arcSag;
                    bx = wireX;
                    by = wireY - bulbDrop;
                }
                else if (edge == GarlandEdge.Left)
                {
                    wireX = 1.2 * scale + arcSag;
                    wireY = tAlong;
                    bx = wireX + bulbDrop;
                    by = wireY;
                }
                else
                {
                    wireX = (width - 1.5 * scale) - arcSag;
                    wireY = tAlong;
                    bx = wireX - bulbDrop;
                    by = wireY;
                }

                // Небольшая ножка-патрон от провода к лампочке
                RasterizeWireSegment(wireAlphaMap, wireX, wireY, bx, by, 1.05 * scale, 195);

                byte r, g, b;
                PickBulbColor(i, style, out r, out g, out b);

                Bulb bulb = new Bulb();
                bulb.X = bx;
                bulb.Y = by;
                bulb.R = r;
                bulb.G = g;
                bulb.B = b;
                bulb.CoreR = (byte)Math.Min(255, (int)Math.Round(r + (255 - r) * 0.52));
                bulb.CoreG = (byte)Math.Min(255, (int)Math.Round(g + (250 - g) * 0.52));
                bulb.CoreB = (byte)Math.Min(255, (int)Math.Round(b + (238 - b) * 0.52));
                bulb.Speed = 1.35 + rng.NextDouble() * 1.15;
                bulb.Phase = i * 0.85 + rng.NextDouble() * 1.4;
                bulbs.Add(bulb);
            }

            foreach (KeyValuePair<int, int> kv in wireAlphaMap)
            {
                WireDot dot = new WireDot();
                dot.Index = kv.Key;
                dot.PremulPixel = PixelUtil.PackPremultiplied(kv.Value, 26, 38, 34);
                wireDots.Add(dot);
            }
        }

        private void RasterizeWireSegment(Dictionary<int, int> map, double x0, double y0, double x1, double y1, double radius, int maxAlpha)
        {
            int minX = Math.Max(0, (int)Math.Floor(Math.Min(x0, x1) - radius - 1.0));
            int maxX = Math.Min(width - 1, (int)Math.Ceiling(Math.Max(x0, x1) + radius + 1.0));
            int minY = Math.Max(0, (int)Math.Floor(Math.Min(y0, y1) - radius - 1.0));
            int maxY = Math.Min(height - 1, (int)Math.Ceiling(Math.Max(y0, y1) + radius + 1.0));

            double dx = x1 - x0;
            double dy = y1 - y0;
            double lenSq = dx * dx + dy * dy;

            for (int y = minY; y <= maxY; y++)
            {
                int row = y * width;
                for (int x = minX; x <= maxX; x++)
                {
                    double t = (lenSq > 1e-6) ? (((x - x0) * dx + (y - y0) * dy) / lenSq) : 0.0;
                    if (t < 0.0) t = 0.0;
                    if (t > 1.0) t = 1.0;

                    double cx = x0 + t * dx;
                    double cy = y0 + t * dy;
                    double dist = Math.Sqrt((x - cx) * (x - cx) + (y - cy) * (y - cy));
                    if (dist >= radius + 0.9)
                    {
                        continue;
                    }

                    double cov = 1.0 - PixelUtil.SmoothStep(Math.Max(0.0, radius - 0.6), radius + 0.9, dist);
                    int a = (int)Math.Round(cov * maxAlpha);
                    if (a <= 0)
                    {
                        continue;
                    }

                    int idx = row + x;
                    int existing;
                    if (!map.TryGetValue(idx, out existing) || a > existing)
                    {
                        map[idx] = a;
                    }
                }
            }
        }

        private static void PickBulbColor(int index, int bulbStyle, out byte r, out byte g, out byte b)
        {
            if (bulbStyle == 0)
            {
                int k = index % 4;
                if (k == 0) { r = 255; g = 214; b = 130; }
                else if (k == 1) { r = 255; g = 194; b = 96; }
                else if (k == 2) { r = 255; g = 228; b = 165; }
                else { r = 255; g = 178; b = 78; }
                return;
            }

            int m = index % 5;
            if (m == 0) { r = 255; g = 76; b = 86; }
            else if (m == 1) { r = 255; g = 198; b = 66; }
            else if (m == 2) { r = 68; g = 224; b = 134; }
            else if (m == 3) { r = 78; g = 186; b = 255; }
            else { r = 224; g = 118; b = 255; }
        }

        public void DrawOnto(int[] targetPixels, int targetWidth, int targetHeight, double elapsed, int animationMode)
        {
            if (targetPixels == null || targetWidth != width || targetHeight != height || haloMask == null || coreMask == null)
            {
                return;
            }

            for (int i = 0; i < wireDots.Count; i++)
            {
                WireDot dot = wireDots[i];
                targetPixels[dot.Index] = PixelUtil.BlendPixelOver(targetPixels[dot.Index], dot.PremulPixel);
            }

            double haloPeak = compact ? 0.46 : 0.56;

            for (int i = 0; i < bulbs.Count; i++)
            {
                Bulb b = bulbs[i];
                double glow;

                if (animationMode == 1)
                {
                    // Мигание (через одну): чередование чётных и нечётных лампочек с быстрым розжигом и затуханием
                    double s = Math.Sin(elapsed * 4.8 + ((i & 1) == 0 ? 0.0 : Math.PI));
                    glow = 0.08 + 0.92 * PixelUtil.SmoothStep(-0.28, 0.28, s);
                }
                else if (animationMode == 2)
                {
                    // Бегущие огни волной по 4 лампочки
                    double d = (elapsed * 4.5 - i) % 4.0;
                    if (d < 0.0) d += 4.0;
                    double active = (d < 0.35)
                        ? PixelUtil.SmoothStep(0.0, 0.35, d)
                        : (1.0 - PixelUtil.SmoothStep(0.35, 1.9, d));
                    glow = 0.10 + 0.90 * active;
                }
                else if (animationMode == 3)
                {
                    // Искрящееся мерцание отдельными вспышками
                    double p = Math.Sin(elapsed * (b.Speed * 2.3) + b.Phase * 2.1)
                        * Math.Sin(elapsed * (b.Speed * 1.17) + b.Phase * 0.7);
                    glow = 0.22 + 0.78 * PixelUtil.SmoothStep(0.35, 0.85, p);
                }
                else if (animationMode == 4)
                {
                    // Постоянный свет
                    glow = 0.95;
                }
                else
                {
                    // 0 = Плавное переливание
                    glow = 0.55 + 0.45 * (0.5 + 0.5 * Math.Sin(elapsed * b.Speed + b.Phase));
                }

                double litFactor = Math.Max(0.0, (glow - 0.10) / 0.90);
                if (litFactor > 1.0) litFactor = 1.0;

                double haloAlpha = haloPeak * litFactor * litFactor;
                if (haloAlpha > 0.01)
                {
                    DrawMaskedGlow(targetPixels, haloMask, b.X, b.Y, b.R, b.G, b.B, haloAlpha);
                }

                double dimScale = 0.45 + 0.55 * litFactor;
                byte br = (byte)Math.Min(255, (int)Math.Round((b.R + (b.CoreR - b.R) * litFactor) * dimScale));
                byte bg = (byte)Math.Min(255, (int)Math.Round((b.G + (b.CoreG - b.G) * litFactor) * dimScale));
                byte bb = (byte)Math.Min(255, (int)Math.Round((b.B + (b.CoreB - b.B) * litFactor) * dimScale));
                double bodyAlpha = 0.22 + 0.74 * litFactor;
                DrawMaskedGlow(targetPixels, coreMask, b.X, b.Y, br, bg, bb, bodyAlpha);

                if (litFactor > 0.15)
                {
                    int sx = (int)Math.Round(b.X);
                    int sy = (int)Math.Round(b.Y);
                    if (sx >= 0 && sx < width && sy >= 0 && sy < height)
                    {
                        int specA = (int)Math.Round(220.0 * litFactor);
                        int spec = PixelUtil.PackPremultiplied(specA, 255, 252, 242);
                        int idx = sy * width + sx;
                        targetPixels[idx] = PixelUtil.BlendPixelOver(targetPixels[idx], spec);
                    }
                }
            }
        }

        private void DrawMaskedGlow(int[] targetPixels, RadialMask mask, double cx, double cy, byte rBase, byte gBase, byte bBase, double alphaMul)
        {
            int size = mask.Size;
            int half = size / 2;
            int startX = (int)Math.Round(cx) - half;
            int startY = (int)Math.Round(cy) - half;

            int alphaScale = (int)Math.Round(alphaMul * 256.0);
            if (alphaScale <= 0) return;
            if (alphaScale > 256) alphaScale = 256;

            byte[] alphas = mask.Alphas;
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
                    if (px < 0 || px >= width)
                    {
                        continue;
                    }

                    int baseA = alphas[srcRow + sx];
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

                    int sr = (rBase * sa + 127) / 255;
                    int sg = (gBase * sa + 127) / 255;
                    int sb = (bBase * sa + 127) / 255;
                    int srcPremul = (sa << 24) | (sr << 16) | (sg << 8) | sb;

                    int dstIdx = dstRow + px;
                    targetPixels[dstIdx] = PixelUtil.BlendPixelOver(targetPixels[dstIdx], srcPremul);
                }
            }
        }
    }

    internal abstract class LayeredOverlayForm : Form
    {
        private IntPtr memDc;
        private IntPtr hBitmap;
        private IntPtr oldBitmap;
        private IntPtr dibBitsPtr;
        private int dibWidth;
        private int dibHeight;
        private Rectangle targetBounds;

        protected Rectangle TargetBounds { get { return targetBounds; } }

        protected LayeredOverlayForm()
        {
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

        protected bool SyncWindowBounds(Rectangle bounds, bool shouldBeVisible, out bool boundsChanged)
        {
            boundsChanged = false;
            if (bounds.Width <= 0 || bounds.Height <= 0)
            {
                if (Visible)
                {
                    Visible = false;
                }
                return false;
            }

            boundsChanged = (bounds != targetBounds);
            targetBounds = bounds;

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

            if (!shouldBeVisible)
            {
                if (Visible)
                {
                    Visible = false;
                }
                return false;
            }

            return true;
        }

        protected void CommitVisibilityAndPosition(bool boundsChanged)
        {
            if (!Visible)
            {
                Visible = true;
            }

            if (boundsChanged)
            {
                NativeMethods.SetWindowPos(
                    Handle,
                    NativeMethods.HWND_TOPMOST,
                    targetBounds.Left,
                    targetBounds.Top,
                    targetBounds.Width,
                    targetBounds.Height,
                    NativeMethods.SWP_NOACTIVATE | NativeMethods.SWP_NOOWNERZORDER);
            }
        }

        protected void PresentPixels(int[] pixels)
        {
            if (!IsHandleCreated || dibBitsPtr == IntPtr.Zero || memDc == IntPtr.Zero)
            {
                return;
            }
            if (dibWidth <= 0 || dibHeight <= 0 || pixels == null || pixels.Length != dibWidth * dibHeight)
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

    internal sealed class SnowOverlayForm : LayeredOverlayForm
    {
        private readonly SnowRenderer snowRenderer;
        private readonly GarlandRenderer taskbarGarland;
        private bool hasRenderedFirstFrame;

        public SnowOverlayForm(int seed)
        {
            snowRenderer = new SnowRenderer(seed);
            taskbarGarland = new GarlandRenderer(seed ^ 0x5A5A);
        }

        public void Configure(
            Rectangle bounds,
            int trayHeight,
            int intensity,
            bool showSnow,
            bool showFrost,
            bool showTaskbarGarland,
            int garlandStyle,
            int garlandAnimation,
            bool shouldBeVisible,
            double elapsed)
        {
            bool boundsChanged;
            if (!SyncWindowBounds(bounds, shouldBeVisible, out boundsChanged))
            {
                return;
            }

            snowRenderer.Configure(bounds.Width, bounds.Height, trayHeight, intensity);

            if (showTaskbarGarland)
            {
                double scale = Math.Max(1.0, Math.Min(2.2, trayHeight / 48.0));
                int yOffset = Math.Max(0, bounds.Height - trayHeight);
                taskbarGarland.Configure(bounds.Width, bounds.Height, GarlandEdge.Top, true, garlandStyle, scale, yOffset);
            }

            if (boundsChanged || !hasRenderedFirstFrame)
            {
                RenderFrame(0.016, showSnow, showFrost, showTaskbarGarland, garlandAnimation, elapsed);
                hasRenderedFirstFrame = true;
            }

            CommitVisibilityAndPosition(boundsChanged);
        }

        public void RenderFrame(double dt, bool showSnow, bool showFrost, bool showTaskbarGarland, int garlandAnimation, double elapsed)
        {
            if (showSnow)
            {
                snowRenderer.Step(dt, showFrost);
            }
            else
            {
                snowRenderer.ClearFrame();
            }

            if (showTaskbarGarland)
            {
                taskbarGarland.DrawOnto(snowRenderer.FramePixels, snowRenderer.Width, snowRenderer.Height, elapsed, garlandAnimation);
            }

            PresentPixels(snowRenderer.FramePixels);
        }
    }

    internal sealed class GarlandOverlayForm : LayeredOverlayForm
    {
        private readonly GarlandRenderer garlandRenderer;
        private readonly GarlandEdge edge;
        private int[] framePixels;
        private int frameWidth;
        private int frameHeight;
        private bool hasRenderedFirstFrame;

        public GarlandOverlayForm(int seed, GarlandEdge edgePosition)
        {
            edge = edgePosition;
            garlandRenderer = new GarlandRenderer(seed);
        }

        public void Configure(Rectangle bounds, int garlandStyle, int garlandAnimation, double scale, bool shouldBeVisible, double elapsed)
        {
            bool boundsChanged;
            if (!SyncWindowBounds(bounds, shouldBeVisible, out boundsChanged))
            {
                return;
            }

            if (framePixels == null || frameWidth != bounds.Width || frameHeight != bounds.Height)
            {
                frameWidth = bounds.Width;
                frameHeight = bounds.Height;
                framePixels = new int[frameWidth * frameHeight];
            }

            garlandRenderer.Configure(frameWidth, frameHeight, edge, false, garlandStyle, scale, 0);

            if (boundsChanged || !hasRenderedFirstFrame)
            {
                RenderFrame(garlandAnimation, elapsed);
                hasRenderedFirstFrame = true;
            }

            CommitVisibilityAndPosition(boundsChanged);
        }

        public void RenderFrame(int garlandAnimation, double elapsed)
        {
            if (framePixels == null || frameWidth <= 0 || frameHeight <= 0)
            {
                return;
            }

            Array.Clear(framePixels, 0, framePixels.Length);
            garlandRenderer.DrawOnto(framePixels, frameWidth, frameHeight, elapsed, garlandAnimation);
            PresentPixels(framePixels);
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
        private readonly Dictionary<string, GarlandOverlayForm[]> screenGarlands;

        private readonly ToolStripMenuItem itemEnabled;
        private readonly ToolStripMenuItem itemFrost;
        private readonly ToolStripMenuItem itemZoneOnly;
        private readonly ToolStripMenuItem itemZoneAbove;
        private readonly ToolStripMenuItem itemLight;
        private readonly ToolStripMenuItem itemMedium;
        private readonly ToolStripMenuItem itemHeavy;
        private readonly ToolStripMenuItem itemGarlandOff;
        private readonly ToolStripMenuItem itemGarlandTaskbar;
        private readonly ToolStripMenuItem itemGarlandTop;
        private readonly ToolStripMenuItem itemGarlandFrame;
        private readonly ToolStripMenuItem itemStyleWarm;
        private readonly ToolStripMenuItem itemStyleMulti;
        private readonly ToolStripMenuItem itemAnimSmooth;
        private readonly ToolStripMenuItem itemAnimBlink;
        private readonly ToolStripMenuItem itemAnimChase;
        private readonly ToolStripMenuItem itemAnimSparkle;
        private readonly ToolStripMenuItem itemAnimStatic;
        private readonly ToolStripMenuItem itemAutostart;

        private double totalElapsed;
        private bool loggedStatus;

        public SnowAppContext()
        {
            baseDir = AppDomain.CurrentDomain.BaseDirectory;
            settings = AppSettings.Load(Path.Combine(baseDir, "settings.ini"));
            overlays = new Dictionary<IntPtr, SnowOverlayForm>();
            screenGarlands = new Dictionary<string, GarlandOverlayForm[]>();
            stopwatch = Stopwatch.StartNew();

            trayCustomIcon = CreateSnowflakeIcon();

            ContextMenuStrip menu = new ContextMenuStrip();

            itemEnabled = new ToolStripMenuItem("Снег включён");
            itemEnabled.CheckOnClick = true;
            itemEnabled.Click += new EventHandler(OnToggleEnabled);

            itemFrost = new ToolStripMenuItem("Иней и снег снизу");
            itemFrost.CheckOnClick = true;
            itemFrost.Click += new EventHandler(OnToggleFrost);

            ToolStripMenuItem itemZone = new ToolStripMenuItem("Зона снега");
            itemZoneOnly = new ToolStripMenuItem("Только панель задач");
            itemZoneOnly.Click += new EventHandler(OnSelectZoneOnly);
            itemZoneAbove = new ToolStripMenuItem("Панель задач + чуть выше");
            itemZoneAbove.Click += new EventHandler(OnSelectZoneAbove);
            itemZone.DropDownItems.Add(itemZoneOnly);
            itemZone.DropDownItems.Add(itemZoneAbove);

            ToolStripMenuItem itemIntensity = new ToolStripMenuItem("Интенсивность снега");
            itemLight = new ToolStripMenuItem("Лёгкий");
            itemLight.Click += new EventHandler(OnSelectIntensityLight);
            itemMedium = new ToolStripMenuItem("Средний");
            itemMedium.Click += new EventHandler(OnSelectIntensityMedium);
            itemHeavy = new ToolStripMenuItem("Снегопад");
            itemHeavy.Click += new EventHandler(OnSelectIntensityHeavy);
            itemIntensity.DropDownItems.Add(itemLight);
            itemIntensity.DropDownItems.Add(itemMedium);
            itemIntensity.DropDownItems.Add(itemHeavy);

            ToolStripMenuItem itemGarland = new ToolStripMenuItem("Гирлянда");
            itemGarlandOff = new ToolStripMenuItem("Выключена");
            itemGarlandOff.Click += new EventHandler(OnSelectGarlandOff);
            itemGarlandTaskbar = new ToolStripMenuItem("На панели задач");
            itemGarlandTaskbar.Click += new EventHandler(OnSelectGarlandTaskbar);
            itemGarlandTop = new ToolStripMenuItem("Сверху экрана");
            itemGarlandTop.Click += new EventHandler(OnSelectGarlandTop);
            itemGarlandFrame = new ToolStripMenuItem("Рамка по краям экрана");
            itemGarlandFrame.Click += new EventHandler(OnSelectGarlandFrame);
            itemGarland.DropDownItems.Add(itemGarlandOff);
            itemGarland.DropDownItems.Add(itemGarlandTaskbar);
            itemGarland.DropDownItems.Add(itemGarlandTop);
            itemGarland.DropDownItems.Add(itemGarlandFrame);

            ToolStripMenuItem itemGarlandStyle = new ToolStripMenuItem("Стиль гирлянды");
            itemStyleWarm = new ToolStripMenuItem("Тёплая золотая");
            itemStyleWarm.Click += new EventHandler(OnSelectStyleWarm);
            itemStyleMulti = new ToolStripMenuItem("Разноцветная");
            itemStyleMulti.Click += new EventHandler(OnSelectStyleMulti);
            itemGarlandStyle.DropDownItems.Add(itemStyleWarm);
            itemGarlandStyle.DropDownItems.Add(itemStyleMulti);

            ToolStripMenuItem itemGarlandAnim = new ToolStripMenuItem("Анимация гирлянды");
            itemAnimSmooth = new ToolStripMenuItem("Плавное переливание");
            itemAnimSmooth.Click += new EventHandler(OnSelectAnimSmooth);
            itemAnimBlink = new ToolStripMenuItem("Мигание (через одну)");
            itemAnimBlink.Click += new EventHandler(OnSelectAnimBlink);
            itemAnimChase = new ToolStripMenuItem("Бегущие огни");
            itemAnimChase.Click += new EventHandler(OnSelectAnimChase);
            itemAnimSparkle = new ToolStripMenuItem("Искрящееся мерцание");
            itemAnimSparkle.Click += new EventHandler(OnSelectAnimSparkle);
            itemAnimStatic = new ToolStripMenuItem("Постоянный свет");
            itemAnimStatic.Click += new EventHandler(OnSelectAnimStatic);
            itemGarlandAnim.DropDownItems.Add(itemAnimSmooth);
            itemGarlandAnim.DropDownItems.Add(itemAnimBlink);
            itemGarlandAnim.DropDownItems.Add(itemAnimChase);
            itemGarlandAnim.DropDownItems.Add(itemAnimSparkle);
            itemGarlandAnim.DropDownItems.Add(itemAnimStatic);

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
            menu.Items.Add(itemGarland);
            menu.Items.Add(itemGarlandStyle);
            menu.Items.Add(itemGarlandAnim);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemAutostart);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemExit);

            trayIcon = new NotifyIcon();
            trayIcon.Icon = trayCustomIcon;
            trayIcon.Text = "Снег и гирлянда для Windows";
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

            SyncOverlays();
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
            itemGarlandOff.Checked = (settings.GarlandMode == 0);
            itemGarlandTaskbar.Checked = (settings.GarlandMode == 1);
            itemGarlandTop.Checked = (settings.GarlandMode == 2);
            itemGarlandFrame.Checked = (settings.GarlandMode == 3);
            itemStyleWarm.Checked = (settings.GarlandStyle == 0);
            itemStyleMulti.Checked = (settings.GarlandStyle == 1);
            itemAnimSmooth.Checked = (settings.GarlandAnimation == 0);
            itemAnimBlink.Checked = (settings.GarlandAnimation == 1);
            itemAnimChase.Checked = (settings.GarlandAnimation == 2);
            itemAnimSparkle.Checked = (settings.GarlandAnimation == 3);
            itemAnimStatic.Checked = (settings.GarlandAnimation == 4);
            itemAutostart.Checked = AppSettings.IsAutostartEnabled();
        }

        private void OnTrayDoubleClick(object sender, EventArgs e)
        {
            settings.Enabled = !settings.Enabled;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnToggleEnabled(object sender, EventArgs e)
        {
            settings.Enabled = itemEnabled.Checked;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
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
            SyncOverlays();
        }

        private void OnSelectZoneAbove(object sender, EventArgs e)
        {
            settings.ZoneMode = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectIntensityLight(object sender, EventArgs e)
        {
            settings.Intensity = 0;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectIntensityMedium(object sender, EventArgs e)
        {
            settings.Intensity = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectIntensityHeavy(object sender, EventArgs e)
        {
            settings.Intensity = 2;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectGarlandOff(object sender, EventArgs e)
        {
            settings.GarlandMode = 0;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectGarlandTaskbar(object sender, EventArgs e)
        {
            settings.GarlandMode = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectGarlandTop(object sender, EventArgs e)
        {
            settings.GarlandMode = 2;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectGarlandFrame(object sender, EventArgs e)
        {
            settings.GarlandMode = 3;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
        }

        private void OnSelectStyleWarm(object sender, EventArgs e)
        {
            settings.GarlandStyle = 0;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
            RenderAllOnce();
        }

        private void OnSelectStyleMulti(object sender, EventArgs e)
        {
            settings.GarlandStyle = 1;
            settings.Save();
            RefreshMenuChecks();
            SyncOverlays();
            RenderAllOnce();
        }

        private void OnSelectAnimSmooth(object sender, EventArgs e)
        {
            SetGarlandAnimation(0);
        }

        private void OnSelectAnimBlink(object sender, EventArgs e)
        {
            SetGarlandAnimation(1);
        }

        private void OnSelectAnimChase(object sender, EventArgs e)
        {
            SetGarlandAnimation(2);
        }

        private void OnSelectAnimSparkle(object sender, EventArgs e)
        {
            SetGarlandAnimation(3);
        }

        private void OnSelectAnimStatic(object sender, EventArgs e)
        {
            SetGarlandAnimation(4);
        }

        private void SetGarlandAnimation(int mode)
        {
            settings.GarlandAnimation = mode;
            settings.Save();
            RefreshMenuChecks();
            RenderAllOnce();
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
            double dt = stopwatch.Elapsed.TotalSeconds;
            stopwatch.Restart();
            if (dt <= 0.0) dt = 0.016;
            if (dt > 0.05) dt = 0.05;
            totalElapsed += dt;

            if (!settings.Enabled && settings.GarlandMode == 0)
            {
                return;
            }

            bool showTaskbarGarland = (settings.GarlandMode == 1);
            foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
            {
                if (kv.Value.Visible)
                {
                    kv.Value.RenderFrame(dt, settings.Enabled, settings.ShowFrost, showTaskbarGarland, settings.GarlandAnimation, totalElapsed);
                }
            }

            if (settings.GarlandMode == 2 || settings.GarlandMode == 3)
            {
                foreach (KeyValuePair<string, GarlandOverlayForm[]> kv in screenGarlands)
                {
                    GarlandOverlayForm[] edges = kv.Value;
                    for (int i = 0; i < edges.Length; i++)
                    {
                        if (edges[i] != null && edges[i].Visible)
                        {
                            edges[i].RenderFrame(settings.GarlandAnimation, totalElapsed);
                        }
                    }
                }
            }
        }

        private void RenderAllOnce()
        {
            bool showTaskbarGarland = (settings.GarlandMode == 1);
            foreach (KeyValuePair<IntPtr, SnowOverlayForm> kv in overlays)
            {
                if (kv.Value.Visible)
                {
                    kv.Value.RenderFrame(0.016, settings.Enabled, settings.ShowFrost, showTaskbarGarland, settings.GarlandAnimation, totalElapsed);
                }
            }

            if (settings.GarlandMode == 2 || settings.GarlandMode == 3)
            {
                foreach (KeyValuePair<string, GarlandOverlayForm[]> kv in screenGarlands)
                {
                    GarlandOverlayForm[] edges = kv.Value;
                    for (int i = 0; i < edges.Length; i++)
                    {
                        if (edges[i] != null && edges[i].Visible)
                        {
                            edges[i].RenderFrame(settings.GarlandAnimation, totalElapsed);
                        }
                    }
                }
            }
        }

        private void OnSyncTick(object sender, EventArgs e)
        {
            SyncOverlays();
        }

        private sealed class TaskbarInfo
        {
            public IntPtr Hwnd;
            public Rectangle Rect;
            public Rectangle MonitorBounds;
            public bool Visible;
        }

        private void SyncOverlays()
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

            bool showTaskbarGarland = (settings.GarlandMode == 1);
            List<TaskbarInfo> trayInfos = new List<TaskbarInfo>();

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

                    if (okMon)
                    {
                        TaskbarInfo ti = new TaskbarInfo();
                        ti.Hwnd = trayHwnd;
                        ti.Rect = rTray;
                        ti.MonitorBounds = new Rectangle(monInfo.rcMonitor.Left, monInfo.rcMonitor.Top, monInfo.rcMonitor.Width, monInfo.rcMonitor.Height);
                        ti.Visible = trayVisible;
                        trayInfos.Add(ti);
                    }

                    if (settings.Enabled && settings.ZoneMode == 1)
                    {
                        int extra = Math.Max(28, (int)Math.Round(trayRect.Height * 0.75));
                        if (okMon)
                        {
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

                    shouldShow = (settings.Enabled || showTaskbarGarland)
                        && trayVisible
                        && onScreen
                        && !globalFullscreen
                        && !monitorCoveredByFullscreen;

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

                form.Configure(
                    overlayBounds,
                    trayH,
                    settings.Intensity,
                    settings.Enabled,
                    settings.ShowFrost,
                    showTaskbarGarland,
                    settings.GarlandStyle,
                    settings.GarlandAnimation,
                    shouldShow,
                    totalElapsed);

                if (shouldShow)
                {
                    form.EnsureAboveTaskbar(trayHwnd);
                }
            }

            SyncScreenEdgeGarlands(trayInfos, globalFullscreen, fgHwnd, fgClass, fgRect, hasFgRect);

            if (!loggedStatus)
            {
                loggedStatus = true;
                logBuf.AppendLine("Started OK");
                WriteStatusLog(logBuf.ToString());
            }
        }

        private void SyncScreenEdgeGarlands(
            List<TaskbarInfo> trayInfos,
            bool globalFullscreen,
            IntPtr fgHwnd,
            string fgClass,
            NativeMethods.RECT fgRect,
            bool hasFgRect)
        {
            bool showTop = (settings.GarlandMode == 2 || settings.GarlandMode == 3);
            bool showFrame = (settings.GarlandMode == 3);

            if (!showTop)
            {
                foreach (KeyValuePair<string, GarlandOverlayForm[]> kv in screenGarlands)
                {
                    GarlandOverlayForm[] arr = kv.Value;
                    for (int i = 0; i < arr.Length; i++)
                    {
                        if (arr[i] != null && arr[i].Visible)
                        {
                            arr[i].Visible = false;
                        }
                    }
                }
                return;
            }

            Screen[] screens = Screen.AllScreens;
            HashSet<string> aliveScreens = new HashSet<string>();
            for (int i = 0; i < screens.Length; i++)
            {
                aliveScreens.Add(screens[i].DeviceName);
            }

            List<string> stale = new List<string>();
            foreach (KeyValuePair<string, GarlandOverlayForm[]> kv in screenGarlands)
            {
                if (!aliveScreens.Contains(kv.Key))
                {
                    stale.Add(kv.Key);
                }
            }
            for (int i = 0; i < stale.Count; i++)
            {
                GarlandOverlayForm[] arr = screenGarlands[stale[i]];
                for (int j = 0; j < arr.Length; j++)
                {
                    if (arr[j] != null) arr[j].Dispose();
                }
                screenGarlands.Remove(stale[i]);
            }

            for (int i = 0; i < screens.Length; i++)
            {
                Screen scr = screens[i];
                Rectangle mon = scr.Bounds;
                NativeMethods.RECT monRect = new NativeMethods.RECT();
                monRect.Left = mon.Left;
                monRect.Top = mon.Top;
                monRect.Right = mon.Right;
                monRect.Bottom = mon.Bottom;

                bool monFullscreen = globalFullscreen || (hasFgRect && IsFullscreenWindowOnMonitor(fgHwnd, fgClass, fgRect, monRect));
                bool visibleOnMon = !monFullscreen;

                IntPtr matchingTrayHwnd = IntPtr.Zero;
                double scale = 1.0;
                for (int t = 0; t < trayInfos.Count; t++)
                {
                    if (trayInfos[t].MonitorBounds == mon)
                    {
                        matchingTrayHwnd = trayInfos[t].Hwnd;
                        scale = Math.Max(1.0, Math.Min(2.2, trayInfos[t].Rect.Height / 48.0));
                        break;
                    }
                }

                int strip = Math.Max(28, Math.Min(64, (int)Math.Round(34.0 * scale)));

                GarlandOverlayForm[] edges;
                if (!screenGarlands.TryGetValue(scr.DeviceName, out edges))
                {
                    edges = new GarlandOverlayForm[4];
                    edges[0] = new GarlandOverlayForm(Environment.TickCount + i * 1009 + 1, GarlandEdge.Top);
                    edges[1] = new GarlandOverlayForm(Environment.TickCount + i * 1009 + 2, GarlandEdge.Bottom);
                    edges[2] = new GarlandOverlayForm(Environment.TickCount + i * 1009 + 3, GarlandEdge.Left);
                    edges[3] = new GarlandOverlayForm(Environment.TickCount + i * 1009 + 4, GarlandEdge.Right);
                    screenGarlands[scr.DeviceName] = edges;
                }

                Rectangle topRect = new Rectangle(mon.Left, mon.Top, mon.Width, strip);
                Rectangle botRect = new Rectangle(mon.Left, mon.Bottom - strip, mon.Width, strip);
                Rectangle leftRect = new Rectangle(mon.Left, mon.Top + strip, strip, Math.Max(0, mon.Height - strip * 2));
                Rectangle rightRect = new Rectangle(mon.Right - strip, mon.Top + strip, strip, Math.Max(0, mon.Height - strip * 2));

                edges[0].Configure(topRect, settings.GarlandStyle, settings.GarlandAnimation, scale, visibleOnMon, totalElapsed);
                edges[1].Configure(botRect, settings.GarlandStyle, settings.GarlandAnimation, scale, showFrame && visibleOnMon, totalElapsed);
                edges[2].Configure(leftRect, settings.GarlandStyle, settings.GarlandAnimation, scale, showFrame && visibleOnMon, totalElapsed);
                edges[3].Configure(rightRect, settings.GarlandStyle, settings.GarlandAnimation, scale, showFrame && visibleOnMon, totalElapsed);

                if (showFrame && visibleOnMon && matchingTrayHwnd != IntPtr.Zero)
                {
                    edges[1].EnsureAboveTaskbar(matchingTrayHwnd);
                }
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

                foreach (KeyValuePair<string, GarlandOverlayForm[]> kv in screenGarlands)
                {
                    GarlandOverlayForm[] arr = kv.Value;
                    for (int i = 0; i < arr.Length; i++)
                    {
                        if (arr[i] != null) arr[i].Dispose();
                    }
                }
                screenGarlands.Clear();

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
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;

            SnowRenderer snow = new SnowRenderer(12345);
            snow.Configure(w, h, h, 1);
            for (int step = 0; step < 60; step++)
            {
                snow.Step(0.033, true);
            }

            int[] snowOnly = new int[w * h];
            Buffer.BlockCopy(snow.FramePixels, 0, snowOnly, 0, snowOnly.Length * 4);

            int topMaxAlpha = 0;
            int midNonZero = 0;
            int bottomFrostNonZero = 0;
            for (int x = 0; x < w; x++)
            {
                int topA = (snowOnly[x] >> 24) & 0xFF;
                if (topA > topMaxAlpha) topMaxAlpha = topA;

                int botA = (snowOnly[(h - 1) * w + x] >> 24) & 0xFF;
                if (botA > 0) bottomFrostNonZero++;
            }
            for (int y = 6; y < h - 10; y++)
            {
                int row = y * w;
                for (int x = 0; x < w; x++)
                {
                    if (((snowOnly[row + x] >> 24) & 0xFF) > 0) midNonZero++;
                }
            }

            // Компактная гирлянда на панели задач (тёплая золотая + разноцветная) поверх снега
            GarlandRenderer tbWarm = new GarlandRenderer(77);
            tbWarm.Configure(w, h, GarlandEdge.Top, true, 0, 1.0, 0);
            int[] warmTaskbarPx = new int[w * h];
            Buffer.BlockCopy(snowOnly, 0, warmTaskbarPx, 0, warmTaskbarPx.Length * 4);
            tbWarm.DrawOnto(warmTaskbarPx, w, h, 0.25, 1);

            GarlandRenderer tbMulti = new GarlandRenderer(88);
            tbMulti.Configure(w, h, GarlandEdge.Top, true, 1, 1.0, 0);
            int[] multiTaskbarPx = new int[w * h];
            Buffer.BlockCopy(snowOnly, 0, multiTaskbarPx, 0, multiTaskbarPx.Length * 4);
            tbMulti.DrawOnto(multiTaskbarPx, w, h, 0.25, 1);

            // Сборный preview-taskbar-garland.png (520px ширина в 2x масштабе, сверху тёплая, снизу разноцветная)
            const int sliceW = 520;
            int cropStart = (w - sliceW) / 2;
            int[] tbCombined = new int[sliceW * (h * 2 + 6)];
            for (int y = 0; y < h; y++)
            {
                for (int x = 0; x < sliceW; x++)
                {
                    tbCombined[y * sliceW + x] = warmTaskbarPx[y * w + cropStart + x];
                    tbCombined[(y + h + 6) * sliceW + x] = multiTaskbarPx[y * w + cropStart + x];
                }
            }
            string tbPreviewPath = Path.Combine(baseDir, "preview-taskbar-garland.png");
            PixelUtil.SaveCompositePng(tbPreviewPath, tbCombined, sliceW, h * 2 + 6, 0, 0, sliceW, h * 2 + 6, 2, Color.FromArgb(27, 32, 41));

            // Гирлянда для краёв экрана: верхняя полоса (тёплая и разноцветная) + левая вертикальная полоса
            const int strip = 34;
            GarlandRenderer topWarm = new GarlandRenderer(101);
            topWarm.Configure(w, strip, GarlandEdge.Top, false, 0, 1.0, 0);
            int[] topWarmPx = new int[w * strip];
            topWarm.DrawOnto(topWarmPx, w, strip, 0.9, 0);

            GarlandRenderer topMulti = new GarlandRenderer(102);
            topMulti.Configure(w, strip, GarlandEdge.Top, false, 1, 1.0, 0);
            int[] topMultiPx = new int[w * strip];
            topMulti.DrawOnto(topMultiPx, w, strip, 0.9, 2);

            GarlandRenderer leftMulti = new GarlandRenderer(103);
            leftMulti.Configure(strip, 320, GarlandEdge.Left, false, 1, 1.0, 0);
            int[] leftMultiPx = new int[strip * 320];
            leftMulti.DrawOnto(leftMultiPx, strip, 320, 0.9, 3);

            // Проверка реального мигания (режим 1: сравнение кадров в разные моменты фазы)
            int[] blinkT1 = new int[w * strip];
            int[] blinkT2 = new int[w * strip];
            topWarm.DrawOnto(blinkT1, w, strip, 0.15, 1);
            topWarm.DrawOnto(blinkT2, w, strip, 0.80, 1);
            int blinkDiff = 0;
            for (int i = 0; i < blinkT1.Length; i++)
            {
                if (blinkT1[i] != blinkT2[i]) blinkDiff++;
            }

            int topWarmGlowing = CountGlowingPixels(topWarmPx);
            int topMultiGlowing = CountGlowingPixels(topMultiPx);
            int leftMultiGlowing = CountGlowingPixels(leftMultiPx);

            int scrW = 540;
            int scrH = 140;
            int[] scrCombined = new int[scrW * scrH];
            for (int y = 0; y < strip; y++)
            {
                for (int x = 0; x < 480; x++)
                {
                    scrCombined[y * scrW + (50 + x)] = topWarmPx[y * w + 700 + x];
                    scrCombined[(y + strip + 10) * scrW + (50 + x)] = topMultiPx[y * w + 700 + x];
                }
            }
            for (int y = 0; y < scrH; y++)
            {
                for (int x = 0; x < strip; x++)
                {
                    scrCombined[y * scrW + x] = PixelUtil.BlendPixelOver(scrCombined[y * scrW + x], leftMultiPx[y * strip + x]);
                }
            }
            string scrPreviewPath = Path.Combine(baseDir, "preview-screen-garland.png");
            PixelUtil.SaveCompositePng(scrPreviewPath, scrCombined, scrW, scrH, 0, 0, scrW, scrH, 2, Color.FromArgb(13, 17, 23));

            string summary = string.Format(
                "SelfTest: topMaxAlpha={0}, midSnowPixels={1}, bottomFrostCoverage={2}/{3}, topWarmGlow={4}, topMultiGlow={5}, leftMultiGlow={6}, blinkDiff={7}",
                topMaxAlpha, midNonZero, bottomFrostNonZero, w, topWarmGlowing, topMultiGlowing, leftMultiGlowing, blinkDiff);

            try
            {
                Console.WriteLine(summary);
                File.WriteAllText(Path.Combine(baseDir, "selftest.log"), summary, Encoding.UTF8);
            }
            catch
            {
            }

            bool ok = (topMaxAlpha <= 25)
                && (midNonZero >= 40)
                && (bottomFrostNonZero == w)
                && (topWarmGlowing > 200)
                && (topMultiGlowing > 200)
                && (leftMultiGlowing > 100)
                && (blinkDiff > 100);
            return ok ? 0 : 1;
        }

        private static int CountGlowingPixels(int[] pixels)
        {
            int count = 0;
            for (int i = 0; i < pixels.Length; i++)
            {
                if (((pixels[i] >> 24) & 0xFF) > 20)
                {
                    count++;
                }
            }
            return count;
        }
    }
}
