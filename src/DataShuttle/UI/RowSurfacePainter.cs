using System;
using System.Drawing;
using System.Runtime.InteropServices;

namespace DataShuttle.UI
{
    /// <summary>
    /// Paints one owner-drawn list row into an off-screen GDI memory surface and
    /// copies the finished pixels to the ListBox window with a single BitBlt.
    /// Drawing directly to the window exposes intermediate erase/draw states on a
    /// high-DPI display. The memory DC is created compatible with the target window
    /// DC so its LOGPIXELS match the control; a Bitmap's GDI DC defaults to 96 DPI
    /// and makes point-sized TextRenderer fonts too small.
    /// </summary>
    internal static class RowSurfacePainter
    {
        private const uint SrcCopy = 0x00CC0020;

        public static bool Blit(IntPtr hwnd, Rectangle clip, Color background, Action<Graphics> draw)
        {
            if (hwnd == IntPtr.Zero || clip.Width <= 0 || clip.Height <= 0) return false;
            IntPtr targetDc = IntPtr.Zero;
            IntPtr memoryDc = IntPtr.Zero;
            IntPtr bitmap = IntPtr.Zero;
            IntPtr previous = IntPtr.Zero;
            try
            {
                targetDc = GetDC(hwnd);
                if (targetDc == IntPtr.Zero) return false;
                memoryDc = CreateCompatibleDC(targetDc);
                if (memoryDc == IntPtr.Zero) return false;
                bitmap = CreateCompatibleBitmap(targetDc, clip.Width, clip.Height);
                if (bitmap == IntPtr.Zero) return false;
                previous = SelectObject(memoryDc, bitmap);
                if (previous == IntPtr.Zero) return false;

                using (Graphics buffer = Graphics.FromHdc(memoryDc))
                {
                    buffer.Clear(background);
                    draw(buffer);
                }
                GdiFlush();
                return BitBlt(targetDc, clip.X, clip.Y, clip.Width, clip.Height,
                    memoryDc, 0, 0, SrcCopy);
            }
            catch { return false; }
            finally
            {
                if (memoryDc != IntPtr.Zero && previous != IntPtr.Zero)
                    SelectObject(memoryDc, previous);
                if (bitmap != IntPtr.Zero) DeleteObject(bitmap);
                if (memoryDc != IntPtr.Zero) DeleteDC(memoryDc);
                if (targetDc != IntPtr.Zero) ReleaseDC(hwnd, targetDc);
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hwnd, IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleBitmap(IntPtr hdc, int width, int height);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr obj);

        [DllImport("gdi32.dll")]
        private static extern bool GdiFlush();

        [DllImport("gdi32.dll")]
        private static extern bool BitBlt(IntPtr dest, int x, int y, int width, int height,
            IntPtr source, int sourceX, int sourceY, uint rop);
    }
}
