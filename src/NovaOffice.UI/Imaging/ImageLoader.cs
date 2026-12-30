using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.UI.Imaging;

/// <summary>
/// Carga las imágenes de los documentos: las que entiende WPF y los metarchivos EMF que Office usa a menudo.
/// Una imagen que no se puede dibujar nunca impide abrir el documento.
/// </summary>
public static class ImageLoader
{
    /// <summary>La imagen, o null si Windows no la sabe dibujar.</summary>
    public static BitmapSource? TryLoad(byte[] bytes)
    {
        if (bytes.Length == 0) return null;
        if (IsEmf(bytes)) return RenderEmf(bytes);
        try
        {
            var image = new BitmapImage();
            image.BeginInit();
            image.CacheOption = BitmapCacheOption.OnLoad;
            image.StreamSource = new MemoryStream(bytes);
            image.EndInit();
            image.Freeze();
            return image;
        }
        catch (Exception ex) when (ex is NotSupportedException or IOException or ArgumentException or InvalidOperationException or OverflowException or COMException)
        {
            return null;
        }
    }

    /// <summary>La imagen o, si no se puede dibujar, un recuadro que lo explica.</summary>
    public static BitmapSource LoadOrPlaceholder(byte[] bytes, double width = 200, double height = 120) =>
        TryLoad(bytes) ?? Placeholder(width, height);

    private static BitmapSource Placeholder(double width, double height)
    {
        width = Math.Clamp(double.IsFinite(width) ? width : 200, 24, 1200);
        height = Math.Clamp(double.IsFinite(height) ? height : 120, 24, 1200);
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            var area = new Rect(0.5, 0.5, width - 1, height - 1);
            dc.DrawRectangle(Brushes.WhiteSmoke, new Pen(Brushes.Gray, 1), area);
            var text = new FormattedText("Imagen que no se puede mostrar (se conserva al guardar)", CultureInfo.CurrentUICulture, FlowDirection.LeftToRight,
                new Typeface("Segoe UI"), 11, Brushes.DimGray, 1.0) { MaxTextWidth = Math.Max(8, width - 12), MaxTextHeight = Math.Max(8, height - 8), TextAlignment = TextAlignment.Center };
            dc.DrawText(text, new Point(6, Math.Max(4, (height - text.Height) / 2)));
        }
        var bitmap = new RenderTargetBitmap((int)width, (int)height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        bitmap.Freeze();
        return bitmap;
    }

    // ───────────── EMF ─────────────

    private static bool IsEmf(byte[] b) => b.Length > 88 && BitConverter.ToInt32(b, 0) == 1 && BitConverter.ToUInt32(b, 40) == 0x464D4520;

    private static BitmapSource? RenderEmf(byte[] bytes)
    {
        // Tamaño del encabezado, en centésimas de milímetro.
        var wide = (double)BitConverter.ToInt32(bytes, 32) - BitConverter.ToInt32(bytes, 24);
        var high = (double)BitConverter.ToInt32(bytes, 36) - BitConverter.ToInt32(bytes, 28);
        if (wide <= 0 || high <= 0) return null;
        // Al doble de la resolución de pantalla para que se vea bien impreso, con un límite de memoria.
        double width = wide / 2540 * 192, height = high / 2540 * 192;
        var scale = Math.Min(1, 3000 / Math.Max(width, height));
        int w = Math.Max(1, (int)(width * scale)), h = Math.Max(1, (int)(height * scale));

        var meta = SetEnhMetaFileBits((uint)bytes.Length, bytes);
        if (meta == IntPtr.Zero) return null;
        var screen = GetDC(IntPtr.Zero);
        var dc = CreateCompatibleDC(screen);
        var bitmap = CreateCompatibleBitmap(screen, w, h);
        try
        {
            if (dc == IntPtr.Zero || bitmap == IntPtr.Zero) return null;
            var previous = SelectObject(dc, bitmap);
            PatBlt(dc, 0, 0, w, h, 0x00FF0062); // fondo blanco
            var area = new NativeRect { Right = w, Bottom = h };
            var ok = PlayEnhMetaFile(dc, meta, ref area);
            SelectObject(dc, previous);
            if (!ok) return null;
            var source = Imaging(bitmap);
            source.Freeze();
            return source;
        }
        catch (COMException) { return null; }
        finally
        {
            if (bitmap != IntPtr.Zero) DeleteObject(bitmap);
            if (dc != IntPtr.Zero) DeleteDC(dc);
            ReleaseDC(IntPtr.Zero, screen);
            DeleteEnhMetaFile(meta);
        }
    }

    private static BitmapSource Imaging(IntPtr bitmap) =>
        System.Windows.Interop.Imaging.CreateBitmapSourceFromHBitmap(bitmap, IntPtr.Zero, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect { public int Left, Top, Right, Bottom; }

    [DllImport("gdi32.dll")] private static extern IntPtr SetEnhMetaFileBits(uint size, byte[] data);
    [DllImport("gdi32.dll")] private static extern bool DeleteEnhMetaFile(IntPtr meta);
    [DllImport("gdi32.dll")] private static extern bool PlayEnhMetaFile(IntPtr dc, IntPtr meta, ref NativeRect area);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int width, int height);
    [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr item);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr item);
    [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern bool PatBlt(IntPtr dc, int x, int y, int width, int height, uint operation);
    [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr window);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr window, IntPtr dc);
}
