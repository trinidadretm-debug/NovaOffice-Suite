using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.Engine.Writing;
using PdfSharp.Pdf;
using static NovaOffice.Pdf.Engine.Editing.SharpHelpers;

namespace NovaOffice.Pdf.Engine.Editing;

public enum ImagePageSize { FitImage, Letter, A4 }

public sealed record PdfMetadata(string Title, string Author, string Subject, string Keywords);

/// <summary>Operaciones sobre documentos completos: crear, combinar, dividir, marcadores, metadatos y conversiones.</summary>
public static class PdfDocumentOps
{
    public const double LetterWidth = 612, LetterHeight = 792, A4Width = 595.28, A4Height = 841.89;

    public static byte[] CreateBlank(double widthPt = LetterWidth, double heightPt = LetterHeight, int pages = 1)
    {
        using var doc = PdfiumDocument.CreateNew();
        for (var i = 0; i < Math.Max(1, pages); i++) doc.InsertBlankPage(i, widthPt, heightPt);
        return doc.Save();
    }

    /// <summary>Une varios PDF en el orden recibido.</summary>
    public static byte[] Merge(IReadOnlyList<byte[]> documents)
    {
        using var target = PdfiumDocument.CreateNew();
        var at = 0;
        foreach (var bytes in documents)
        {
            using var source = PdfiumDocument.Load(bytes);
            var count = source.PageCount;
            target.ImportPages(source, Enumerable.Range(0, count).ToArray(), at);
            at += count;
        }
        return target.Save();
    }

    /// <summary>Documento nuevo con las páginas indicadas (en ese orden).</summary>
    public static byte[] Extract(byte[] bytes, IReadOnlyList<int> pages)
    {
        using var source = PdfiumDocument.Load(bytes);
        using var target = PdfiumDocument.CreateNew();
        target.ImportPages(source, pages.ToArray(), 0);
        target.CopyViewerPreferences(source);
        return target.Save();
    }

    /// <summary>Divide en trozos de <paramref name="pagesPerPart"/> páginas.</summary>
    public static IReadOnlyList<byte[]> SplitEvery(byte[] bytes, int pagesPerPart)
    {
        using var source = PdfiumDocument.Load(bytes);
        var count = source.PageCount;
        var parts = new List<byte[]>();
        for (var start = 0; start < count; start += Math.Max(1, pagesPerPart))
            parts.Add(Extract(bytes, Enumerable.Range(start, Math.Min(pagesPerPart, count - start)).ToList()));
        return parts;
    }

    /// <summary>Interpreta intervalos como "1-3, 5, 8-10" (base 1). Devuelve índices base 0 válidos.</summary>
    public static IReadOnlyList<int> ParseRanges(string text, int pageCount)
    {
        var result = new List<int>();
        foreach (var part in text.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var bounds = part.Split('-', StringSplitOptions.TrimEntries);
            if (bounds.Length == 1 && int.TryParse(bounds[0], out var single))
            {
                if (single >= 1 && single <= pageCount) result.Add(single - 1);
            }
            else if (bounds.Length == 2)
            {
                var from = bounds[0].Length == 0 ? 1 : int.TryParse(bounds[0], out var f) ? f : -1;
                var to = bounds[1].Length == 0 ? pageCount : int.TryParse(bounds[1], out var t) ? t : -1;
                if (from < 1 || to < 1) continue;
                var step = from <= to ? 1 : -1;
                for (var p = from; p != to + step; p += step)
                    if (p >= 1 && p <= pageCount) result.Add(p - 1);
            }
        }
        return result;
    }

    /// <summary>
    /// Páginas que usan rellenos con patrón o sombreados directamente en su contenido. Editar el
    /// contenido de esas páginas (PDFium reescribe la página entera) puede perder esos degradados.
    /// </summary>
    public static IReadOnlyList<int> PagesWithPatterns(byte[] bytes, IEnumerable<int> pages)
    {
        var result = new List<int>();
        PdfDocument doc;
        try
        {
            doc = Open(bytes, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import);
        }
        catch (InvalidDataException)
        {
            return result;
        }
        foreach (var p in pages)
        {
            if (p < 0 || p >= doc.PageCount) continue;
            var resources = Dict(doc.Pages[p].Elements["/Resources"]);
            if (resources is null) continue;
            bool NonEmpty(string key) => Dict(resources.Elements[key]) is { Elements.Count: > 0 };
            if (NonEmpty("/Pattern") || NonEmpty("/Shading")) result.Add(p);
        }
        return result;
    }

    // ───────────────────────────── Marcadores y metadatos ─────────────────────────────

    public static byte[] AddBookmark(byte[] bytes, string title, int pageIndex, IReadOnlyList<int>? parentPath = null)
    {
        var doc = Open(bytes);
        var collection = doc.Outlines;
        if (parentPath is not null)
            foreach (var i in parentPath)
            {
                if (i < 0 || i >= collection.Count) break;
                collection = collection[i].Outlines;
            }
        collection.Add(title, doc.Pages[Math.Clamp(pageIndex, 0, doc.PageCount - 1)], true);
        doc.PageMode = PdfPageMode.UseOutlines;
        return Save(doc);
    }

    public static byte[] RenameBookmark(byte[] bytes, IReadOnlyList<int> path, string title)
    {
        var doc = Open(bytes);
        if (Find(doc, path) is { } outline) outline.Title = title;
        return Save(doc);
    }

    public static byte[] DeleteBookmark(byte[] bytes, IReadOnlyList<int> path)
    {
        var doc = Open(bytes);
        if (path.Count == 0) return bytes;
        var collection = doc.Outlines;
        for (var k = 0; k < path.Count - 1; k++)
        {
            if (path[k] >= collection.Count) return bytes;
            collection = collection[path[k]].Outlines;
        }
        if (path[^1] < collection.Count) collection.RemoveAt(path[^1]);
        return Save(doc);
    }

    private static PdfOutline? Find(PdfDocument doc, IReadOnlyList<int> path)
    {
        PdfOutline? current = null;
        var collection = doc.Outlines;
        foreach (var i in path)
        {
            if (i < 0 || i >= collection.Count) return null;
            current = collection[i];
            collection = current.Outlines;
        }
        return current;
    }

    public static PdfMetadata ReadMetadata(PdfiumDocument doc) =>
        new(doc.GetMetadata("Title"), doc.GetMetadata("Author"), doc.GetMetadata("Subject"), doc.GetMetadata("Keywords"));

    public static byte[] WriteMetadata(byte[] bytes, PdfMetadata metadata)
    {
        var doc = Open(bytes);
        doc.Info.Title = metadata.Title;
        doc.Info.Author = metadata.Author;
        doc.Info.Subject = metadata.Subject;
        doc.Info.Keywords = metadata.Keywords;
        return Save(doc);
    }

    /// <summary>Guarda sin objetos huérfanos y con los flujos de contenido comprimidos.</summary>
    public static byte[] Optimize(byte[] bytes)
    {
        var doc = Open(bytes);
        doc.Options.CompressContentStreams = true;
        doc.Options.NoCompression = false;
        doc.Options.FlateEncodeMode = PdfFlateEncodeMode.BestCompression;
        return Save(doc);
    }

    // ───────────────────────────── Conversiones ─────────────────────────────

    /// <summary>Texto de todas las páginas, separadas por una línea con el número de página.</summary>
    public static string ExtractText(PdfiumDocument doc)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < doc.PageCount; i++)
        {
            if (i > 0) sb.Append("\r\n\r\n");
            sb.Append("── Página ").Append(i + 1).Append(" ──\r\n");
            sb.Append(doc.GetPageText(i).Replace("\r\n", "\n").Replace("\n", "\r\n"));
        }
        return sb.ToString();
    }

    public static byte[] RenderPageImage(PdfiumDocument doc, int pageIndex, double dpi, bool jpeg)
    {
        var bitmap = doc.Render(pageIndex, dpi / 72, annotations: true, printing: true);
        BitmapEncoder encoder = jpeg ? new JpegBitmapEncoder { QualityLevel = 90 } : new PngBitmapEncoder();
        var frame = new FormatConvertedBitmap(bitmap, jpeg ? PixelFormats.Bgr24 : PixelFormats.Bgra32, null, 0);
        encoder.Frames.Add(BitmapFrame.Create(new CachedBitmap(frame, BitmapCreateOptions.None, BitmapCacheOption.OnLoad), null, null, null));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    /// <summary>Crea un PDF con una imagen por página (fotos, escaneos).</summary>
    public static byte[] FromImages(IReadOnlyList<byte[]> images, ImagePageSize pageSize, PdfQuality quality = PdfQuality.Standard)
    {
        var builder = new PdfDocumentBuilder(new PdfBuildOptions { Quality = quality, Title = "Imágenes" });
        foreach (var data in images)
        {
            var image = PdfiumEditing.Decode(data);
            var dpiX = image.DpiX > 1 ? image.DpiX : 96;
            var dpiY = image.DpiY > 1 ? image.DpiY : 96;
            var natural = new Size(image.PixelWidth * 96 / dpiX, image.PixelHeight * 96 / dpiY);
            Size page;
            Rect target;
            if (pageSize == ImagePageSize.FitImage)
            {
                page = natural;
                target = new Rect(natural);
            }
            else
            {
                var w = (pageSize == ImagePageSize.A4 ? A4Width : LetterWidth) / 0.75;
                var h = (pageSize == ImagePageSize.A4 ? A4Height : LetterHeight) / 0.75;
                if (natural.Width > natural.Height) (w, h) = (h, w);
                page = new Size(w, h);
                const double margin = 36;
                var scale = Math.Min((w - 2 * margin) / natural.Width, (h - 2 * margin) / natural.Height);
                scale = Math.Min(scale, 1.5);
                var size = new Size(natural.Width * scale, natural.Height * scale);
                target = new Rect((w - size.Width) / 2, (h - size.Height) / 2, size.Width, size.Height);
            }
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen()) dc.DrawImage(image, target);
            builder.AddPage(visual, page);
        }
        return builder.ToBytes();
    }

    /// <summary>
    /// Convierte a PDF/A-2b para archivo: cada página se reproduce como imagen a la resolución de la
    /// calidad elegida, con una capa de texto invisible (buscable y copiable) y los marcadores.
    /// Así el resultado cumple la norma aunque el original tenga fuentes sin incrustar o cifrado.
    /// </summary>
    public static byte[] ToPdfA(PdfiumDocument doc, PdfQuality quality, string title, string author)
    {
        var dpi = quality switch { PdfQuality.High => 300, PdfQuality.Minimum => 150, _ => 200 };
        var builder = new PdfDocumentBuilder(new PdfBuildOptions { PdfA = true, Quality = quality == PdfQuality.Minimum ? PdfQuality.Minimum : PdfQuality.High, Title = title, Author = author });
        for (var i = 0; i < doc.PageCount; i++)
        {
            var sizePt = doc.GetPageSize(i);
            var page = new Size(sizePt.Width / 0.75, sizePt.Height / 0.75);
            var bitmap = doc.Render(i, dpi / 72.0, annotations: true, printing: true);
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen()) dc.DrawImage(bitmap, new Rect(page));
            builder.AddPage(visual, page);
            foreach (var (text, box) in Words(doc.GetChars(i)))
                builder.AddInvisibleText(i, text, new Rect(box.X / 0.75, box.Y / 0.75, box.Width / 0.75, box.Height / 0.75));
        }
        void AddBookmarks(IEnumerable<PdfBookmark> items, int level)
        {
            foreach (var b in items)
            {
                if (b.PageIndex >= 0) builder.AddBookmark(b.Title, level, b.PageIndex, (b.Top ?? 0) / 0.75);
                AddBookmarks(b.Children, level + 1);
            }
        }
        AddBookmarks(doc.GetBookmarks(), 1);
        return builder.ToBytes();
    }

    /// <summary>Agrupa los caracteres de una página en palabras con su caja.</summary>
    public static IEnumerable<(string Text, Rect Box)> Words(IReadOnlyList<PdfChar> chars)
    {
        var sb = new StringBuilder();
        var box = Rect.Empty;
        foreach (var c in chars)
        {
            var breakHere = char.IsWhiteSpace(c.Value) || c.Box.IsEmpty || c.Box.Width <= 0
                            || !box.IsEmpty && (Math.Abs(c.Box.Top - box.Top) > box.Height * 0.6 || c.Box.Left < box.Left - 1 || c.Box.Left - box.Right > c.Box.Height * 0.5);
            if (breakHere && sb.Length > 0)
            {
                yield return (sb.ToString(), box);
                sb.Clear();
                box = Rect.Empty;
            }
            if (char.IsWhiteSpace(c.Value) || c.Box.IsEmpty || c.Box.Width <= 0) continue;
            sb.Append(c.Value);
            box = box.IsEmpty ? c.Box : Rect.Union(box, c.Box);
        }
        if (sb.Length > 0) yield return (sb.ToString(), box);
    }
}
