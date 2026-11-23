using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.Pdf.Engine.Pdfium;

public enum PdfObjectKind { Text = 1, Path = 2, Image = 3, Shading = 4, Form = 5 }

/// <summary>Objeto del contenido de una página (texto, imagen, trazado…) con su caja en coordenadas de visualización.</summary>
public sealed record PdfPageObject(int Index, PdfObjectKind Kind, Rect Bounds, string Text, double FontSize, string FontName, bool FontEmbedded, Color Color);

/// <summary>Anotación existente (para el panel de comentarios, seleccionar y borrar).</summary>
public sealed record PdfAnnotationInfo(int Index, string Subtype, Rect Bounds, string Contents, string Author, Color? Color, IReadOnlyList<Rect> Quads);

/// <summary>Resultado de editar un texto: si hubo que cambiar de fuente se informa al usuario.</summary>
public sealed record TextEditResult(bool FontReplaced, string FontUsed);

/// <summary>
/// Edición del contenido con PDFium: textos e imágenes de la página, capa de texto invisible
/// (OCR), ocultación permanente por rasterizado y recompresión de imágenes. Todas las
/// coordenadas son de visualización (puntos, origen arriba a la izquierda, con el giro aplicado).
/// </summary>
public static unsafe class PdfiumEditing
{
    // ───────────────────────────── Objetos ─────────────────────────────

    public static IReadOnlyList<PdfPageObject> ListObjects(PdfiumDocument doc, int pageIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var text = Native.FPDFText_LoadPage(page.Page);
            try
            {
                var list = new List<PdfPageObject>();
                var count = Native.FPDFPage_CountObjects(page.Page);
                for (var i = 0; i < count; i++)
                {
                    var obj = Native.FPDFPage_GetObject(page.Page, i);
                    var kind = (PdfObjectKind)Native.FPDFPageObj_GetType(obj);
                    if (Native.FPDFPageObj_GetBounds(obj, out var l, out var b, out var r, out var t) == 0) continue;
                    var bounds = PdfiumDocument.ToDisplay(page.Page, l, b, r, t);
                    string content = "", fontName = "";
                    double size = 0;
                    var embedded = true;
                    var color = Colors.Black;
                    if (kind == PdfObjectKind.Text)
                    {
                        var o = obj;
                        var tp = text;
                        content = Pdfium.ReadUtf16((buf, len) => Native.FPDFTextObj_GetText(o, tp, (void*)buf, len));
                        if (Native.FPDFTextObj_GetFontSize(obj, out var fs) != 0)
                        {
                            Native.Matrix tm;
                            Native.FPDFPageObj_GetMatrix(obj, &tm);
                            size = fs * Math.Sqrt(Math.Abs(tm.A * tm.D - tm.B * tm.C));
                        }
                        var font = Native.FPDFTextObj_GetFont(obj);
                        if (font != IntPtr.Zero)
                        {
                            fontName = FontName(font);
                            embedded = Native.FPDFFont_GetIsEmbedded(font) == 1;
                        }
                        if (Native.FPDFPageObj_GetFillColor(obj, out var cr, out var cg, out var cb, out var ca) != 0)
                            color = Color.FromArgb((byte)ca, (byte)cr, (byte)cg, (byte)cb);
                    }
                    list.Add(new PdfPageObject(i, kind, bounds, content.TrimEnd(' ', '\r', '\n'), size, fontName, embedded, color));
                }
                return list;
            }
            finally
            {
                if (text != IntPtr.Zero) Native.FPDFText_ClosePage(text);
            }
        }
    }

    private static string FontName(IntPtr font)
    {
        var length = Native.FPDFFont_GetBaseFontName(font, null, 0);
        if (length <= 1) return "";
        var buffer = new byte[(int)length];
        fixed (byte* b = buffer) Native.FPDFFont_GetBaseFontName(font, b, length);
        var name = Encoding.UTF8.GetString(buffer, 0, (int)length - 1);
        var plus = name.IndexOf('+');
        return plus == 6 ? name[(plus + 1)..] : name;
    }

    /// <summary>Mueve un objeto un desplazamiento expresado en coordenadas de visualización.</summary>
    public static void MoveObject(PdfiumDocument doc, int pageIndex, int objectIndex, Vector delta)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPage_GetObject(page.Page, objectIndex);
            if (obj == IntPtr.Zero) throw new ArgumentOutOfRangeException(nameof(objectIndex));
            var a = PdfiumDocument.ToPdf(page.Page, new Point(0, 0));
            var b = PdfiumDocument.ToPdf(page.Page, new Point(delta.X, delta.Y));
            Native.FPDFPageObj_Transform(obj, 1, 0, 0, 1, b.X - a.X, b.Y - a.Y);
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    /// <summary>Coloca una imagen (u objeto) exactamente en el rectángulo de visualización indicado.</summary>
    public static void ResizeImage(PdfiumDocument doc, int pageIndex, int objectIndex, Rect display)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPage_GetObject(page.Page, objectIndex);
            if (obj == IntPtr.Zero || Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_IMAGE) throw new InvalidOperationException("Sólo se puede cambiar el tamaño de las imágenes.");
            var (ma, mb, mc, md, me, mf) = UnitSquare(page.Page, display);
            Native.FPDFImageObj_SetMatrix(obj, ma, mb, mc, md, me, mf);
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    public static void DeleteObject(PdfiumDocument doc, int pageIndex, int objectIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPage_GetObject(page.Page, objectIndex);
            if (obj == IntPtr.Zero) return;
            if (Native.FPDFPage_RemoveObject(page.Page, obj) != 0) Native.FPDFPageObj_Destroy(obj);
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    /// <summary>Matriz que lleva el cuadrado unidad al rectángulo de visualización (sirve con páginas giradas).</summary>
    private static (double, double, double, double, double, double) UnitSquare(IntPtr page, Rect display)
    {
        var p0 = PdfiumDocument.ToPdf(page, display.BottomLeft);
        var p1 = PdfiumDocument.ToPdf(page, display.BottomRight);
        var p3 = PdfiumDocument.ToPdf(page, display.TopLeft);
        return (p1.X - p0.X, p1.Y - p0.Y, p3.X - p0.X, p3.Y - p0.Y, p0.X, p0.Y);
    }

    /// <summary>Ejes unitarios de la página vista (derecha y arriba) expresados en el espacio del PDF.</summary>
    private static (Vector Right, Vector Up) Axes(IntPtr page)
    {
        var o = PdfiumDocument.ToPdf(page, new Point(0, 100));
        var r = PdfiumDocument.ToPdf(page, new Point(100, 100));
        var u = PdfiumDocument.ToPdf(page, new Point(0, 0));
        var right = r - o;
        var up = u - o;
        right.Normalize();
        up.Normalize();
        return (right, up);
    }

    // ───────────────────────────── Texto ─────────────────────────────

    /// <summary>
    /// Cambia el texto de un objeto conservando su fuente, tamaño, color y posición. Si la fuente
    /// incrustada es un subconjunto sin los caracteres nuevos, se usa la fuente estándar más parecida.
    /// </summary>
    public static TextEditResult EditText(PdfiumDocument doc, int pageIndex, int objectIndex, string newText)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPage_GetObject(page.Page, objectIndex);
            if (obj == IntPtr.Zero || Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_TEXT)
                throw new InvalidOperationException("El objeto no es un texto.");
            var font = Native.FPDFTextObj_GetFont(obj);
            var available = AvailableChars(page.Page, font);
            var fontName = font == IntPtr.Zero ? "" : FontName(font);
            var embedded = font != IntPtr.Zero && Native.FPDFFont_GetIsEmbedded(font) == 1;
            var canKeep = font != IntPtr.Zero && newText.All(c => char.IsWhiteSpace(c) && available.Contains(' ') || available.Contains(c) || !embedded && Encodable(font, c));
            if (canKeep)
            {
                Native.FPDFText_SetText(obj, newText);
                Native.FPDFPage_GenerateContent(page.Page);
                return new TextEditResult(false, fontName);
            }

            // Sustituto: fuente estándar del PDF (siempre disponible en cualquier visor).
            var standard = StandardFontFor(fontName);
            Native.FPDFTextObj_GetFontSize(obj, out var size);
            Native.Matrix m;
            Native.FPDFPageObj_GetMatrix(obj, &m);
            Native.FPDFPageObj_GetFillColor(obj, out var r, out var g, out var b, out var a);
            IntPtr replacement;
            fixed (byte* name = Pdfium.Ascii(standard)) replacement = Native.FPDFPageObj_NewTextObj(doc.Handle, name, size);
            Native.FPDFText_SetText(replacement, newText);
            Native.FPDFPageObj_SetMatrix(replacement, &m);
            Native.FPDFPageObj_SetFillColor(replacement, r, g, b, a == 0 ? 255 : a);
            Native.FPDFPage_InsertObject(page.Page, replacement);
            if (Native.FPDFPage_RemoveObject(page.Page, obj) != 0) Native.FPDFPageObj_Destroy(obj);
            Native.FPDFPage_GenerateContent(page.Page);
            return new TextEditResult(true, standard);
        }
    }

    private static bool Encodable(IntPtr font, char c) => Native.FPDFFont_GetGlyphWidth(font, c, 12, out var w) != 0 && (w > 0 || c == ' ');

    /// <summary>Caracteres que ya aparecen en la página con esta fuente (garantiza que el subconjunto los tiene).</summary>
    private static HashSet<char> AvailableChars(IntPtr page, IntPtr font)
    {
        var set = new HashSet<char>();
        if (font == IntPtr.Zero) return set;
        var text = Native.FPDFText_LoadPage(page);
        try
        {
            var count = Native.FPDFPage_CountObjects(page);
            for (var i = 0; i < count; i++)
            {
                var obj = Native.FPDFPage_GetObject(page, i);
                if (Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_TEXT || Native.FPDFTextObj_GetFont(obj) != font) continue;
                var o = obj;
                foreach (var c in Pdfium.ReadUtf16((buf, len) => Native.FPDFTextObj_GetText(o, text, (void*)buf, len))) set.Add(c);
            }
        }
        finally
        {
            if (text != IntPtr.Zero) Native.FPDFText_ClosePage(text);
        }
        return set;
    }

    /// <summary>Fuente estándar (las 14 de PDF) más parecida al nombre original.</summary>
    public static string StandardFontFor(string fontName)
    {
        var n = fontName.ToLowerInvariant();
        var bold = n.Contains("bold") || n.Contains("black") || n.Contains("heavy") || n.Contains("semibold");
        var italic = n.Contains("italic") || n.Contains("oblique");
        if (n.Contains("courier") || n.Contains("mono") || n.Contains("consol"))
            return "Courier" + (bold || italic ? "-" + (bold ? "Bold" : "") + (italic ? "Oblique" : "") : "");
        if (n.Contains("times") || n.Contains("serif") && !n.Contains("sans") || n.Contains("georgia") || n.Contains("cambria") || n.Contains("garamond") || n.Contains("book"))
            return bold && italic ? "Times-BoldItalic" : bold ? "Times-Bold" : italic ? "Times-Italic" : "Times-Roman";
        return "Helvetica" + (bold || italic ? "-" + (bold ? "Bold" : "") + (italic ? "Oblique" : "") : "");
    }

    /// <summary>Añade un texto nuevo con una fuente estándar. <paramref name="baseline"/> es el inicio de la línea base.</summary>
    public static void AddText(PdfiumDocument doc, int pageIndex, Point baseline, string text, string standardFont, double size, Color color)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var (right, up) = Axes(page.Page);
            var lines = text.Replace("\r", "").Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (lines[i].Length == 0) continue;
                IntPtr obj;
                fixed (byte* name = Pdfium.Ascii(standardFont)) obj = Native.FPDFPageObj_NewTextObj(doc.Handle, name, (float)size);
                Native.FPDFText_SetText(obj, lines[i]);
                Native.FPDFPageObj_SetFillColor(obj, color.R, color.G, color.B, color.A);
                var origin = PdfiumDocument.ToPdf(page.Page, new Point(baseline.X, baseline.Y + i * size * 1.2));
                Native.FPDFPageObj_Transform(obj, right.X, right.Y, up.X, up.Y, origin.X, origin.Y);
                Native.FPDFPage_InsertObject(page.Page, obj);
            }
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    /// <summary>Capa de texto invisible (OCR): cada palabra se ajusta a su caja para que buscar y copiar funcionen.</summary>
    public static void AddInvisibleWords(PdfiumDocument doc, int pageIndex, IEnumerable<(string Text, Rect Box)> words)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var (right, up) = Axes(page.Page);
            foreach (var (word, box) in words)
            {
                if (string.IsNullOrWhiteSpace(word) || box.Width <= 0 || box.Height <= 0) continue;
                var size = box.Height * 0.9;
                IntPtr obj;
                fixed (byte* name = Pdfium.Ascii("Helvetica")) obj = Native.FPDFPageObj_NewTextObj(doc.Handle, name, (float)size);
                Native.FPDFText_SetText(obj, word);
                Native.FPDFTextObj_SetTextRenderMode(obj, 3);
                Native.FPDFPageObj_GetBounds(obj, out var l, out _, out var r, out _);
                var natural = Math.Max(0.1, r - l);
                var sx = box.Width / natural;
                var origin = PdfiumDocument.ToPdf(page.Page, new Point(box.Left, box.Bottom - box.Height * 0.18));
                Native.FPDFPageObj_Transform(obj, sx, 0, 0, 1, 0, 0);
                Native.FPDFPageObj_Transform(obj, right.X, right.Y, up.X, up.Y, origin.X, origin.Y);
                Native.FPDFPage_InsertObject(page.Page, obj);
            }
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    // ───────────────────────────── Imágenes ─────────────────────────────

    /// <summary>Inserta una imagen (PNG, JPEG, BMP, TIFF…) en el rectángulo de visualización indicado.</summary>
    public static void AddImage(PdfiumDocument doc, int pageIndex, Rect display, byte[] imageData)
    {
        var isJpeg = imageData.Length > 3 && imageData[0] == 0xFF && imageData[1] == 0xD8;
        BitmapSource? decoded = null;
        if (!isJpeg) decoded = Decode(imageData);
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var obj = Native.FPDFPageObj_NewImageObj(doc.Handle);
            var p = page.Page;
            if (isJpeg) LoadJpeg(&p, obj, imageData);
            else SetBitmap(&p, obj, decoded!);
            var (a, b, c, d, e, f) = UnitSquare(page.Page, display);
            Native.FPDFImageObj_SetMatrix(obj, a, b, c, d, e, f);
            Native.FPDFPage_InsertObject(page.Page, obj);
            Native.FPDFPage_GenerateContent(page.Page);
        }
    }

    internal static BitmapSource Decode(byte[] data)
    {
        var decoder = BitmapDecoder.Create(new MemoryStream(data), BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
        var frame = decoder.Frames[0];
        frame.Freeze();
        return frame;
    }

    private static readonly Native.GetBlockFn GetBlock = (param, position, buffer, size) =>
    {
        var data = _jpegSource!;
        if (position + size > data.Length) return 0;
        Marshal.Copy(data, (int)position, (IntPtr)buffer, (int)size);
        return 1;
    };
    private static byte[]? _jpegSource;

    private static void LoadJpeg(IntPtr* page, IntPtr imageObj, byte[] jpeg)
    {
        _jpegSource = jpeg;
        try
        {
            var access = new Native.FileAccess { FileLen = (uint)jpeg.Length, GetBlock = Marshal.GetFunctionPointerForDelegate(GetBlock), Param = IntPtr.Zero };
            if (Native.FPDFImageObj_LoadJpegFileInline(page, 1, imageObj, &access) == 0)
                throw new InvalidDataException("La imagen JPEG no es válida.");
        }
        finally
        {
            _jpegSource = null;
        }
    }

    private static void SetBitmap(IntPtr* page, IntPtr imageObj, BitmapSource source)
    {
        var converted = new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);
        var w = converted.PixelWidth;
        var h = converted.PixelHeight;
        var stride = w * 4;
        var pixels = new byte[stride * h];
        converted.CopyPixels(pixels, stride, 0);
        fixed (byte* px = pixels)
        {
            var bitmap = Native.FPDFBitmap_CreateEx(w, h, Native.FPDFBitmap_BGRA, (IntPtr)px, stride);
            try
            {
                if (Native.FPDFImageObj_SetBitmap(page, 1, imageObj, bitmap) == 0) throw new InvalidDataException("No se pudo insertar la imagen.");
            }
            finally
            {
                Native.FPDFBitmap_Destroy(bitmap);
            }
        }
    }

    internal static byte[] Jpeg(BitmapSource source, int quality)
    {
        var encoder = new JpegBitmapEncoder { QualityLevel = quality };
        encoder.Frames.Add(BitmapFrame.Create(new FormatConvertedBitmap(source, PixelFormats.Bgr24, null, 0)));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Reduce las imágenes que superan <paramref name="maxDpi"/> y las vuelve a comprimir en JPEG.
    /// Las imágenes con transparencia se dejan como están. Devuelve cuántas se recomprimieron.
    /// </summary>
    public static int CompressImages(PdfiumDocument doc, double maxDpi, int jpegQuality)
    {
        var changed = 0;
        var pages = doc.PageCount;
        for (var p = 0; p < pages; p++)
        {
            lock (Pdfium.Sync)
            {
                using var page = doc.OpenPage(p);
                var count = Native.FPDFPage_CountObjects(page.Page);
                for (var i = 0; i < count; i++)
                {
                    var obj = Native.FPDFPage_GetObject(page.Page, i);
                    if (Native.FPDFPageObj_GetType(obj) != Native.FPDF_PAGEOBJ_IMAGE || Native.FPDFPageObj_HasTransparency(obj) != 0) continue;
                    if (Native.FPDFImageObj_GetImagePixelSize(obj, out var pw, out var ph) == 0 || pw < 32 || ph < 32) continue;
                    Native.FPDFPageObj_GetBounds(obj, out var l, out var b, out var r, out var t);
                    var inches = Math.Max(0.05, Math.Max(r - l, t - b) / 72);
                    var dpi = Math.Max(pw, ph) / inches;
                    var bitmap = Native.FPDFImageObj_GetBitmap(obj);
                    if (bitmap == IntPtr.Zero) continue;
                    BitmapSource source;
                    try
                    {
                        source = FromPdfiumBitmap(bitmap);
                    }
                    finally
                    {
                        Native.FPDFBitmap_Destroy(bitmap);
                    }
                    if (dpi > maxDpi)
                    {
                        var scale = maxDpi / dpi;
                        source = new TransformedBitmap(source, new ScaleTransform(scale, scale));
                    }
                    else if (pw * ph < 300 * 300) continue;
                    var jpeg = Jpeg(source, jpegQuality);
                    var pg = page.Page;
                    Native.Matrix m;
                    Native.FPDFPageObj_GetMatrix(obj, &m);
                    LoadJpeg(&pg, obj, jpeg);
                    Native.FPDFPageObj_SetMatrix(obj, &m);
                    changed++;
                }
                Native.FPDFPage_GenerateContent(page.Page);
            }
        }
        return changed;
    }

    private static BitmapSource FromPdfiumBitmap(IntPtr bitmap)
    {
        var w = Native.FPDFBitmap_GetWidth(bitmap);
        var h = Native.FPDFBitmap_GetHeight(bitmap);
        var stride = Native.FPDFBitmap_GetStride(bitmap);
        var format = Native.FPDFBitmap_GetFormat(bitmap);
        var pixels = new byte[stride * h];
        Marshal.Copy(Native.FPDFBitmap_GetBuffer(bitmap), pixels, 0, pixels.Length);
        var pf = format switch
        {
            1 => PixelFormats.Gray8,
            2 => PixelFormats.Bgr24,
            3 => PixelFormats.Bgr32,
            _ => PixelFormats.Bgra32,
        };
        var source = BitmapSource.Create(w, h, 96, 96, pf, null, pixels, stride);
        source.Freeze();
        return source;
    }

    // ───────────────────────────── Ocultar datos (redacción) ─────────────────────────────

    /// <summary>
    /// Elimina de forma permanente lo que hay bajo los rectángulos: la página se convierte en una
    /// imagen con las zonas en negro (no queda texto, vector ni imagen recuperable debajo) y se le
    /// añade una capa de texto invisible sólo con el texto que no se ocultó, para que siga siendo buscable.
    /// </summary>
    public static void Redact(PdfiumDocument doc, int pageIndex, IReadOnlyList<Rect> areas, double dpi = 200)
    {
        if (areas.Count == 0) return;
        var chars = doc.GetChars(pageIndex);
        var keep = new List<(string, Rect)>();
        var word = new StringBuilder();
        Rect wordBox = Rect.Empty;
        void Flush()
        {
            if (word.Length > 0 && !wordBox.IsEmpty) keep.Add((word.ToString(), wordBox));
            word.Clear();
            wordBox = Rect.Empty;
        }
        foreach (var c in chars)
        {
            var hidden = areas.Any(a => a.IntersectsWith(c.Box));
            if (hidden || char.IsWhiteSpace(c.Value) || c.Box.IsEmpty)
            {
                Flush();
                continue;
            }
            if (!wordBox.IsEmpty && (Math.Abs(c.Box.Top - wordBox.Top) > wordBox.Height * 0.5 || c.Box.Left < wordBox.Left)) Flush();
            word.Append(c.Value);
            wordBox = wordBox.IsEmpty ? c.Box : Rect.Union(wordBox, c.Box);
        }
        Flush();

        var scale = dpi / 72;
        var (pixels, width, height, stride) = doc.RenderBgra(pageIndex, scale, annotations: false, printing: true, Colors.White);
        foreach (var area in areas)
        {
            var x0 = Math.Clamp((int)Math.Floor(area.Left * scale), 0, width);
            var x1 = Math.Clamp((int)Math.Ceiling(area.Right * scale), 0, width);
            var y0 = Math.Clamp((int)Math.Floor(area.Top * scale), 0, height);
            var y1 = Math.Clamp((int)Math.Ceiling(area.Bottom * scale), 0, height);
            for (var y = y0; y < y1; y++)
            for (var x = x0; x < x1; x++)
            {
                var i = y * stride + x * 4;
                pixels[i] = pixels[i + 1] = pixels[i + 2] = 0;
                pixels[i + 3] = 255;
            }
        }

        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            while (Native.FPDFPage_CountObjects(page.Page) > 0)
            {
                var obj = Native.FPDFPage_GetObject(page.Page, 0);
                if (Native.FPDFPage_RemoveObject(page.Page, obj) == 0) break;
                Native.FPDFPageObj_Destroy(obj);
            }
            var size = new Size(Native.FPDF_GetPageWidthF(page.Page), Native.FPDF_GetPageHeightF(page.Page));
            var image = Native.FPDFPageObj_NewImageObj(doc.Handle);
            var p = page.Page;
            fixed (byte* px = pixels)
            {
                var bitmap = Native.FPDFBitmap_CreateEx(width, height, Native.FPDFBitmap_BGRA, (IntPtr)px, stride);
                try { Native.FPDFImageObj_SetBitmap(&p, 1, image, bitmap); }
                finally { Native.FPDFBitmap_Destroy(bitmap); }
            }
            var (a, b, c, d, e, f) = UnitSquare(page.Page, new Rect(size));
            Native.FPDFImageObj_SetMatrix(image, a, b, c, d, e, f);
            Native.FPDFPage_InsertObject(page.Page, image);

            // Anotaciones que tocan las zonas ocultas: también se eliminan.
            for (var i = Native.FPDFPage_GetAnnotCount(page.Page) - 1; i >= 0; i--)
            {
                var annot = Native.FPDFPage_GetAnnot(page.Page, i);
                Native.RectF r;
                var hasRect = Native.FPDFAnnot_GetRect(annot, &r) != 0;
                var annotBox = hasRect ? PdfiumDocument.ToDisplay(page.Page, r.Left, r.Bottom, r.Right, r.Top) : Rect.Empty;
                var hit = hasRect && areas.Any(area => area.IntersectsWith(annotBox));
                Native.FPDFPage_CloseAnnot(annot);
                if (hit) Native.FPDFPage_RemoveAnnot(page.Page, i);
            }
            Native.FPDFPage_GenerateContent(page.Page);
        }
        AddInvisibleWords(doc, pageIndex, keep);
    }

    // ───────────────────────────── Anotaciones (lectura y borrado) ─────────────────────────────

    public static IReadOnlyList<PdfAnnotationInfo> ListAnnotations(PdfiumDocument doc, int pageIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var list = new List<PdfAnnotationInfo>();
            var count = Native.FPDFPage_GetAnnotCount(page.Page);
            for (var i = 0; i < count; i++)
            {
                var annot = Native.FPDFPage_GetAnnot(page.Page, i);
                if (annot == IntPtr.Zero) continue;
                try
                {
                    var subtype = SubtypeName(Native.FPDFAnnot_GetSubtype(annot));
                    Native.RectF r;
                    var bounds = Native.FPDFAnnot_GetRect(annot, &r) != 0 ? PdfiumDocument.ToDisplay(page.Page, r.Left, r.Bottom, r.Right, r.Top) : Rect.Empty;
                    var contents = AnnotString(annot, "Contents");
                    var author = AnnotString(annot, "T");
                    Color? color = Native.FPDFAnnot_GetColor(annot, 0, out var cr, out var cg, out var cb, out var ca) != 0
                        ? Color.FromArgb(255, (byte)cr, (byte)cg, (byte)cb) : null;
                    var quads = new List<Rect>();
                    var qc = (int)Native.FPDFAnnot_CountAttachmentPoints(annot);
                    for (var q = 0; q < qc; q++)
                    {
                        Native.QuadPoints qp;
                        if (Native.FPDFAnnot_GetAttachmentPoints(annot, (nuint)q, &qp) == 0) continue;
                        var box = PdfiumDocument.ToDisplay(page.Page, Math.Min(qp.X1, qp.X3), Math.Min(qp.Y3, qp.Y4), Math.Max(qp.X2, qp.X4), Math.Max(qp.Y1, qp.Y2));
                        quads.Add(box);
                    }
                    list.Add(new PdfAnnotationInfo(i, subtype, bounds, contents, author, color, quads));
                }
                finally
                {
                    Native.FPDFPage_CloseAnnot(annot);
                }
            }
            return list;
        }
    }

    private static string AnnotString(IntPtr annot, string key)
    {
        fixed (byte* k = Pdfium.Ascii(key))
        {
            var kp = k;
            return Pdfium.ReadUtf16((buf, len) => Native.FPDFAnnot_GetStringValue(annot, kp, (void*)buf, len));
        }
    }

    public static void RemoveAnnotation(PdfiumDocument doc, int pageIndex, int annotIndex)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            Native.FPDFPage_RemoveAnnot(page.Page, annotIndex);
        }
    }

    /// <summary>Mueve una anotación (notas, sellos, formas, dibujos: su apariencia se recoloca con el rectángulo).</summary>
    public static void MoveAnnotation(PdfiumDocument doc, int pageIndex, int annotIndex, Rect display)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Native.FPDFPage_GetAnnot(page.Page, annotIndex);
            if (annot == IntPtr.Zero) return;
            try
            {
                var a = PdfiumDocument.ToPdf(page.Page, display.TopLeft);
                var b = PdfiumDocument.ToPdf(page.Page, display.BottomRight);
                var rect = new Native.RectF { Left = (float)Math.Min(a.X, b.X), Right = (float)Math.Max(a.X, b.X), Bottom = (float)Math.Min(a.Y, b.Y), Top = (float)Math.Max(a.Y, b.Y) };
                Native.FPDFAnnot_SetRect(annot, &rect);
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
    }

    public static string SubtypeName(int subtype) => subtype switch
    {
        1 => "Text", 2 => "Link", 3 => "FreeText", 4 => "Line", 5 => "Square", 6 => "Circle", 7 => "Polygon", 8 => "PolyLine",
        9 => "Highlight", 10 => "Underline", 11 => "Squiggly", 12 => "StrikeOut", 13 => "Stamp", 14 => "Caret", 15 => "Ink",
        16 => "Popup", 17 => "FileAttachment", 18 => "Sound", 19 => "Movie", 20 => "Widget", 21 => "Screen", 22 => "PrinterMark",
        23 => "TrapNet", 24 => "Watermark", 25 => "3D", 26 => "RichMedia", 27 => "XFAWidget", 28 => "Redact",
        _ => "Unknown",
    };
}
