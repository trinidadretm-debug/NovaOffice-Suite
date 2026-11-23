using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.Pdf.Engine.Pdfium;

/// <summary>Extracción para las conversiones (PDF → Word, Excel, PowerPoint).</summary>
public static unsafe class PdfiumExtraction
{
    /// <summary>Imagen tal como se ve en la página (con máscara y escala aplicadas). Null si no se puede.</summary>
    public static BitmapSource? GetImage(PdfiumDocument doc, int pageIndex, int objectIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPage_GetObject(page.Page, objectIndex);
            if (obj == IntPtr.Zero || Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_IMAGE) return null;
            var bitmap = Native.FPDFImageObj_GetRenderedBitmap(doc.Handle, page.Page, obj);
            if (bitmap == IntPtr.Zero) return null;
            try
            {
                var w = Native.FPDFBitmap_GetWidth(bitmap);
                var h = Native.FPDFBitmap_GetHeight(bitmap);
                var stride = Native.FPDFBitmap_GetStride(bitmap);
                if (w <= 0 || h <= 0) return null;
                var pixels = new byte[stride * h];
                Marshal.Copy(Native.FPDFBitmap_GetBuffer(bitmap), pixels, 0, pixels.Length);
                var format = Native.FPDFBitmap_GetFormat(bitmap) switch
                {
                    1 => PixelFormats.Gray8,
                    2 => PixelFormats.Bgr24,
                    3 => PixelFormats.Bgr32,
                    _ => PixelFormats.Bgra32,
                };
                var source = BitmapSource.Create(w, h, 96, 96, format, null, pixels, stride);
                source.Freeze();
                return source;
            }
            finally
            {
                Native.FPDFBitmap_Destroy(bitmap);
            }
        }
    }

    /// <summary>
    /// Dibuja la página sin sus textos (fondo, imágenes y gráficos), para poner encima cuadros de
    /// texto editables al convertir a PowerPoint.
    /// </summary>
    public static BitmapSource RenderWithoutText(byte[] bytes, int pageIndex, double scale)
    {
        using var copy = PdfiumDocument.Load(bytes);
        lock (Pdfium.Sync)
        {
            using var page = copy.OpenPage(pageIndex);
            for (var i = Native.FPDFPage_CountObjects(page.Page) - 1; i >= 0; i--)
            {
                var obj = Native.FPDFPage_GetObject(page.Page, i);
                if (Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_TEXT) continue;
                if (Native.FPDFPage_RemoveObject(page.Page, obj) != 0) Native.FPDFPageObj_Destroy(obj);
            }
            Native.FPDFPage_GenerateContent(page.Page);
        }
        var saved = copy.Save();
        using var clean = PdfiumDocument.Load(saved);
        return clean.Render(pageIndex, scale, annotations: false, printing: true);
    }

    public static byte[] Png(BitmapSource source)
    {
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(source));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }
}

/// <summary>Una línea de texto reconstruida a partir de los caracteres (para las conversiones).</summary>
public sealed record TextLine(string Text, Rect Box, double FontSize, bool Bold, bool Italic, Color Color, string FontName, IReadOnlyList<(string Text, Rect Box)> Words);

public static class TextLayout
{
    /// <summary>Agrupa los caracteres en líneas (orden de lectura: de arriba abajo, de izquierda a derecha).</summary>
    public static List<TextLine> Lines(IReadOnlyList<PdfChar> chars)
    {
        var lines = new List<List<PdfChar>>();
        List<PdfChar>? current = null;
        foreach (var c in chars)
        {
            if (c.Value is '\r' or '\n')
            {
                current = null;
                continue;
            }
            if (c.Box.IsEmpty || c.Box.Height <= 0) continue;
            if (current is { Count: > 0 })
            {
                var last = current[^1];
                var sameLine = Math.Abs((last.Box.Top + last.Box.Bottom) / 2 - (c.Box.Top + c.Box.Bottom) / 2) < Math.Max(last.Box.Height, c.Box.Height) * 0.5
                               && c.Box.Left >= last.Box.Left - 1 && c.Box.Left - last.Box.Right < Math.Max(c.FontSize, 6) * 3;
                if (!sameLine) current = null;
            }
            if (current is null)
            {
                current = new List<PdfChar>();
                lines.Add(current);
            }
            current.Add(c);
        }
        var result = new List<TextLine>();
        foreach (var line in lines)
        {
            var text = new string(line.Select(c => c.Value).ToArray()).Trim();
            if (text.Length == 0) continue;
            var box = line.Where(c => !char.IsWhiteSpace(c.Value)).Aggregate(Rect.Empty, (acc, c) => { acc.Union(c.Box); return acc; });
            var main = line.Where(c => !char.IsWhiteSpace(c.Value)).GroupBy(c => (Math.Round(c.FontSize), c.Bold, c.Italic, c.Color)).OrderByDescending(g => g.Count()).First().First();
            var words = new List<(string, Rect)>();
            var word = new System.Text.StringBuilder();
            var wordBox = Rect.Empty;
            foreach (var c in line)
            {
                if (char.IsWhiteSpace(c.Value))
                {
                    if (word.Length > 0) words.Add((word.ToString(), wordBox));
                    word.Clear();
                    wordBox = Rect.Empty;
                    continue;
                }
                if (word.Length > 0 && c.Box.Left - wordBox.Right > c.FontSize * 0.8)
                {
                    words.Add((word.ToString(), wordBox));
                    word.Clear();
                    wordBox = Rect.Empty;
                }
                word.Append(c.Value);
                wordBox = wordBox.IsEmpty ? c.Box : Rect.Union(wordBox, c.Box);
            }
            if (word.Length > 0) words.Add((word.ToString(), wordBox));
            result.Add(new TextLine(text, box, main.FontSize, main.Bold, main.Italic, main.Color, main.FontName, words));
        }
        return result.OrderBy(l => Math.Round(l.Box.Top / 3)).ThenBy(l => l.Box.Left).ToList();
    }
}
