using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace NovaOffice.Pdf.Engine.Pdfium;

public enum MarkupKind { Highlight = 9, Underline = 10, Squiggly = 11, StrikeOut = 12 }

public enum ShapeKind { Rectangle, Ellipse, Line, Arrow }

/// <summary>Sellos predefinidos (texto en mayúsculas con fecha y autor).</summary>
public static class StampLabels
{
    public static readonly IReadOnlyList<(string Label, Color Color)> All = new[]
    {
        ("APROBADO", Color.FromRgb(0x1E, 0x8E, 0x3E)),
        ("REVISADO", Color.FromRgb(0x1A, 0x5F, 0xB4)),
        ("RECIBIDO", Color.FromRgb(0x1A, 0x5F, 0xB4)),
        ("PAGADO", Color.FromRgb(0x1E, 0x8E, 0x3E)),
        ("BORRADOR", Color.FromRgb(0x6B, 0x6B, 0x6B)),
        ("CONFIDENCIAL", Color.FromRgb(0xB4, 0x12, 0x3A)),
        ("URGENTE", Color.FromRgb(0xB4, 0x12, 0x3A)),
        ("RECHAZADO", Color.FromRgb(0xB4, 0x12, 0x3A)),
        ("COPIA", Color.FromRgb(0x6B, 0x6B, 0x6B)),
    };
}

/// <summary>
/// Crea anotaciones con PDFium. Resaltados, notas, formas y dibujos usan las apariencias
/// estándar que genera PDFium (se escriben en el archivo, así se ven igual en cualquier
/// visor); sellos, cuadros de texto y firmas se componen con objetos de texto, trazados e imágenes.
/// </summary>
public static unsafe class PdfAnnotator
{
    private const int Text = 1, Square = 5, Circle = 6, Stamp = 13, Ink = 15;
    private const int FlagPrint = 4, FlagNoZoom = 8, FlagNoRotate = 16;

    private static IntPtr Create(IntPtr page, int subtype, string author, string contents)
    {
        var annot = Native.FPDFPage_CreateAnnot(page, subtype);
        if (annot == IntPtr.Zero) throw new InvalidOperationException("PDFium no pudo crear la anotación.");
        SetString(annot, "T", author);
        if (contents.Length > 0) SetString(annot, "Contents", contents);
        var date = DateDate(DateTimeOffset.Now);
        SetString(annot, "M", date);
        SetString(annot, "CreationDate", date);
        SetString(annot, "NM", "nova-" + Guid.NewGuid().ToString("N"));
        Native.FPDFAnnot_SetFlags(annot, FlagPrint);
        return annot;
    }

    private static string DateDate(DateTimeOffset when)
    {
        var o = when.Offset.Duration();
        return $"D:{when:yyyyMMddHHmmss}{(when.Offset < TimeSpan.Zero ? "-" : "+")}{o.Hours:D2}'{o.Minutes:D2}'";
    }

    private static void SetString(IntPtr annot, string key, string value)
    {
        fixed (byte* k = Pdfium.Ascii(key)) Native.FPDFAnnot_SetStringValue(annot, k, value);
    }

    private static void SetRect(IntPtr page, IntPtr annot, Rect display)
    {
        var a = PdfiumDocument.ToPdf(page, display.TopLeft);
        var b = PdfiumDocument.ToPdf(page, display.BottomRight);
        var c = PdfiumDocument.ToPdf(page, display.TopRight);
        var d = PdfiumDocument.ToPdf(page, display.BottomLeft);
        var rect = new Native.RectF
        {
            Left = (float)new[] { a.X, b.X, c.X, d.X }.Min(),
            Right = (float)new[] { a.X, b.X, c.X, d.X }.Max(),
            Bottom = (float)new[] { a.Y, b.Y, c.Y, d.Y }.Min(),
            Top = (float)new[] { a.Y, b.Y, c.Y, d.Y }.Max(),
        };
        Native.FPDFAnnot_SetRect(annot, &rect);
    }

    private static void SetColor(IntPtr annot, int type, Color c) => Native.FPDFAnnot_SetColor(annot, type, c.R, c.G, c.B, c.A);

    /// <summary>Hace que PDFium genere y guarde en el documento las apariencias de las anotaciones nuevas.</summary>
    private static void Finish(PdfiumDocument doc, int pageIndex)
    {
        doc.Render(pageIndex, 0.05);
    }

    // ───────────────────────────── Marcado de texto ─────────────────────────────

    public static void AddTextMarkup(PdfiumDocument doc, int pageIndex, MarkupKind kind, IReadOnlyList<Rect> lines, Color color, string author, string note = "")
    {
        if (lines.Count == 0) return;
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Create(page.Page, (int)kind, author, note);
            try
            {
                var union = lines.Aggregate(Rect.Empty, (acc, r) => { acc.Union(r); return acc; });
                SetRect(page.Page, annot, union);
                SetColor(annot, 0, Color.FromArgb(255, color.R, color.G, color.B));
                foreach (var line in lines)
                {
                    var tl = PdfiumDocument.ToPdf(page.Page, line.TopLeft);
                    var tr = PdfiumDocument.ToPdf(page.Page, line.TopRight);
                    var bl = PdfiumDocument.ToPdf(page.Page, line.BottomLeft);
                    var br = PdfiumDocument.ToPdf(page.Page, line.BottomRight);
                    var quad = new Native.QuadPoints
                    {
                        X1 = (float)tl.X, Y1 = (float)tl.Y, X2 = (float)tr.X, Y2 = (float)tr.Y,
                        X3 = (float)bl.X, Y3 = (float)bl.Y, X4 = (float)br.X, Y4 = (float)br.Y,
                    };
                    Native.FPDFAnnot_AppendAttachmentPoints(annot, &quad);
                }
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
        Finish(doc, pageIndex);
    }

    // ───────────────────────────── Notas, formas y dibujo ─────────────────────────────

    public static void AddNote(PdfiumDocument doc, int pageIndex, Point at, string text, string author, Color color)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Create(page.Page, Text, author, text);
            try
            {
                SetRect(page.Page, annot, new Rect(at.X, at.Y, 20, 20));
                SetColor(annot, 0, Color.FromArgb(255, color.R, color.G, color.B));
                Native.FPDFAnnot_SetFlags(annot, FlagPrint | FlagNoZoom | FlagNoRotate);
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
        Finish(doc, pageIndex);
    }

    public static void AddInk(PdfiumDocument doc, int pageIndex, IReadOnlyList<IReadOnlyList<Point>> strokes, Color color, double width, string author, string contents = "")
    {
        var valid = strokes.Where(s => s.Count >= 2).ToList();
        if (valid.Count == 0) return;
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Create(page.Page, Ink, author, contents);
            try
            {
                var bounds = Rect.Empty;
                foreach (var p in valid.SelectMany(s => s)) bounds.Union(p);
                bounds.Inflate(width + 1, width + 1);
                SetRect(page.Page, annot, bounds);
                SetColor(annot, 0, color);
                Native.FPDFAnnot_SetBorder(annot, 0, 0, (float)width);
                foreach (var stroke in valid)
                {
                    var points = new Native.PointF[stroke.Count];
                    for (var i = 0; i < stroke.Count; i++)
                    {
                        var p = PdfiumDocument.ToPdf(page.Page, stroke[i]);
                        points[i] = new Native.PointF { X = (float)p.X, Y = (float)p.Y };
                    }
                    fixed (Native.PointF* pts = points) Native.FPDFAnnot_AddInkStroke(annot, pts, (nuint)points.Length);
                }
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
        Finish(doc, pageIndex);
    }

    public static void AddShape(PdfiumDocument doc, int pageIndex, ShapeKind kind, Point from, Point to, Color stroke, Color? fill, double width, string author)
    {
        if (kind is ShapeKind.Line or ShapeKind.Arrow)
        {
            var strokes = new List<IReadOnlyList<Point>> { new[] { from, to } };
            if (kind == ShapeKind.Arrow)
            {
                var dir = from - to;
                if (dir.Length > 0.1)
                {
                    dir.Normalize();
                    var size = Math.Max(12, width * 5);
                    var left = new Matrix();
                    left.Rotate(25);
                    var right = new Matrix();
                    right.Rotate(-25);
                    strokes.Add(new[] { to + left.Transform(dir) * size, to, to + right.Transform(dir) * size });
                }
            }
            AddInk(doc, pageIndex, strokes, stroke, width, author, kind == ShapeKind.Arrow ? "Flecha" : "Línea");
            return;
        }
        var rect = new Rect(from, to);
        if (rect.Width < 2 || rect.Height < 2) return;
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Create(page.Page, kind == ShapeKind.Ellipse ? Circle : Square, author, "");
            try
            {
                SetRect(page.Page, annot, rect);
                SetColor(annot, 0, stroke);
                if (fill is { } f) SetColor(annot, 1, f);
                Native.FPDFAnnot_SetBorder(annot, 0, 0, (float)width);
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
        Finish(doc, pageIndex);
    }

    // ───────────────────────────── Sellos, cuadros de texto y firmas ─────────────────────────────

    /// <summary>Sello de texto (APROBADO, BORRADOR…) con autor y fecha, centrado en <paramref name="center"/>.</summary>
    public static void AddStamp(PdfiumDocument doc, int pageIndex, Point center, string label, Color color, string author)
    {
        var date = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.GetCultureInfo("es-DO"));
        var subtitle = author.Length > 0 ? $"{author} · {date}" : date;
        const double titleSize = 22, subSize = 8.5;
        var titleWidth = MeasureStandard("Helvetica-Bold", label, titleSize);
        var subWidth = MeasureStandard("Helvetica", subtitle, subSize);
        var width = Math.Max(titleWidth, subWidth) + 28;
        var height = titleSize + subSize + 20;
        var rect = new Rect(center.X - width / 2, center.Y - height / 2, width, height);
        AddComposite(doc, pageIndex, rect, label, author, (page, annot, frame) =>
        {
            AppendRoundedRect(doc, page, annot, frame, color, 2.2);
            AppendText(doc, page, annot, "Helvetica-Bold", titleSize, color, label, new Point(frame.Left + (frame.Width - titleWidth) / 2, frame.Top + 8 + titleSize * 0.8));
            AppendText(doc, page, annot, "Helvetica", subSize, color, subtitle, new Point(frame.Left + (frame.Width - subWidth) / 2, frame.Bottom - 8));
        });
    }

    /// <summary>Cuadro de texto (comentario visible en la página) con ajuste de líneas.</summary>
    public static void AddTextBox(PdfiumDocument doc, int pageIndex, Rect rect, string text, double size, Color color, bool border, string author)
    {
        var lines = Wrap(text, "Helvetica", size, Math.Max(20, rect.Width - 8));
        var height = Math.Max(rect.Height, lines.Count * size * 1.25 + 8);
        rect = new Rect(rect.X, rect.Y, rect.Width, height);
        AddComposite(doc, pageIndex, rect, text, author, (page, annot, frame) =>
        {
            if (border) AppendRect(doc, page, annot, frame, color, 0.8);
            for (var i = 0; i < lines.Count; i++)
                AppendText(doc, page, annot, "Helvetica", size, color, lines[i], new Point(frame.Left + 4, frame.Top + 4 + size * (0.9 + i * 1.25)));
        });
    }

    /// <summary>Imagen como sello (firmas dibujadas, escritas o desde archivo; logotipos).</summary>
    public static void AddImageStamp(PdfiumDocument doc, int pageIndex, Rect rect, byte[] imageData, string author, string contents)
    {
        var decoded = PdfiumEditing.Decode(imageData);
        AddComposite(doc, pageIndex, rect, contents, author, (page, annot, frame) =>
        {
            var image = Native.FPDFPageObj_NewImageObj(doc.Handle);
            var converted = new System.Windows.Media.Imaging.FormatConvertedBitmap(decoded, PixelFormats.Bgra32, null, 0);
            var w = converted.PixelWidth;
            var h = converted.PixelHeight;
            var pixels = new byte[w * h * 4];
            converted.CopyPixels(pixels, w * 4, 0);
            var p = page;
            fixed (byte* px = pixels)
            {
                var bitmap = Native.FPDFBitmap_CreateEx(w, h, Native.FPDFBitmap_BGRA, (IntPtr)px, w * 4);
                try { Native.FPDFImageObj_SetBitmap(&p, 1, image, bitmap); }
                finally { Native.FPDFBitmap_Destroy(bitmap); }
            }
            var p0 = PdfiumDocument.ToPdf(page, frame.BottomLeft);
            var p1 = PdfiumDocument.ToPdf(page, frame.BottomRight);
            var p3 = PdfiumDocument.ToPdf(page, frame.TopLeft);
            Native.FPDFImageObj_SetMatrix(image, p1.X - p0.X, p1.Y - p0.Y, p3.X - p0.X, p3.Y - p0.Y, p0.X, p0.Y);
            Native.FPDFAnnot_AppendObject(annot, image);
        });
    }

    private static void AddComposite(PdfiumDocument doc, int pageIndex, Rect rect, string contents, string author, Action<IntPtr, IntPtr, Rect> build)
    {
        lock (Pdfium.Sync)
        {
            using var page = doc.OpenPage(pageIndex);
            var annot = Create(page.Page, Stamp, author, contents);
            try
            {
                SetRect(page.Page, annot, rect);
                build(page.Page, annot, rect);
            }
            finally
            {
                Native.FPDFPage_CloseAnnot(annot);
            }
        }
    }

    private static void AppendText(PdfiumDocument doc, IntPtr page, IntPtr annot, string font, double size, Color color, string text, Point baseline)
    {
        IntPtr obj;
        fixed (byte* name = Pdfium.Ascii(font)) obj = Native.FPDFPageObj_NewTextObj(doc.Handle, name, (float)size);
        Native.FPDFText_SetText(obj, text);
        Native.FPDFPageObj_SetFillColor(obj, color.R, color.G, color.B, 255);
        var origin = PdfiumDocument.ToPdf(page, baseline);
        var right = PdfiumDocument.ToPdf(page, new Point(baseline.X + 1, baseline.Y)) - origin;
        var up = PdfiumDocument.ToPdf(page, new Point(baseline.X, baseline.Y - 1)) - origin;
        Native.FPDFPageObj_Transform(obj, right.X, right.Y, up.X, up.Y, origin.X, origin.Y);
        Native.FPDFAnnot_AppendObject(annot, obj);
    }

    private static void AppendRect(PdfiumDocument doc, IntPtr page, IntPtr annot, Rect frame, Color color, double width)
    {
        var inset = Rect.Inflate(frame, -width, -width);
        var path = NewPath(page, inset.TopLeft);
        LineTo(page, path, inset.TopRight);
        LineTo(page, path, inset.BottomRight);
        LineTo(page, path, inset.BottomLeft);
        Native.FPDFPath_Close(path);
        Stroke(path, color, width);
        Native.FPDFAnnot_AppendObject(annot, path);
    }

    private static void AppendRoundedRect(PdfiumDocument doc, IntPtr page, IntPtr annot, Rect frame, Color color, double width)
    {
        var r = Rect.Inflate(frame, -width, -width);
        var radius = Math.Min(8, Math.Min(r.Width, r.Height) / 4);
        const double k = 0.5523;
        var path = NewPath(page, new Point(r.Left + radius, r.Top));
        LineTo(page, path, new Point(r.Right - radius, r.Top));
        Bezier(page, path, new Point(r.Right - radius + radius * k, r.Top), new Point(r.Right, r.Top + radius - radius * k), new Point(r.Right, r.Top + radius));
        LineTo(page, path, new Point(r.Right, r.Bottom - radius));
        Bezier(page, path, new Point(r.Right, r.Bottom - radius + radius * k), new Point(r.Right - radius + radius * k, r.Bottom), new Point(r.Right - radius, r.Bottom));
        LineTo(page, path, new Point(r.Left + radius, r.Bottom));
        Bezier(page, path, new Point(r.Left + radius - radius * k, r.Bottom), new Point(r.Left, r.Bottom - radius + radius * k), new Point(r.Left, r.Bottom - radius));
        LineTo(page, path, new Point(r.Left, r.Top + radius));
        Bezier(page, path, new Point(r.Left, r.Top + radius - radius * k), new Point(r.Left + radius - radius * k, r.Top), new Point(r.Left + radius, r.Top));
        Native.FPDFPath_Close(path);
        Stroke(path, color, width);
        Native.FPDFAnnot_AppendObject(annot, path);
    }

    private static IntPtr NewPath(IntPtr page, Point start)
    {
        var p = PdfiumDocument.ToPdf(page, start);
        return Native.FPDFPageObj_CreateNewPath((float)p.X, (float)p.Y);
    }

    private static void LineTo(IntPtr page, IntPtr path, Point to)
    {
        var p = PdfiumDocument.ToPdf(page, to);
        Native.FPDFPath_LineTo(path, (float)p.X, (float)p.Y);
    }

    private static void Bezier(IntPtr page, IntPtr path, Point c1, Point c2, Point end)
    {
        var a = PdfiumDocument.ToPdf(page, c1);
        var b = PdfiumDocument.ToPdf(page, c2);
        var c = PdfiumDocument.ToPdf(page, end);
        Native.FPDFPath_BezierTo(path, (float)a.X, (float)a.Y, (float)b.X, (float)b.Y, (float)c.X, (float)c.Y);
    }

    private static void Stroke(IntPtr path, Color color, double width)
    {
        Native.FPDFPageObj_SetStrokeColor(path, color.R, color.G, color.B, 255);
        Native.FPDFPageObj_SetStrokeWidth(path, (float)width);
        Native.FPDFPath_SetDrawMode(path, 0, 1);
    }

    // ───────────────────────────── Medidas de las fuentes estándar ─────────────────────────────

    /// <summary>Ancho de un texto en una fuente estándar (métricas de Arial ≈ Helvetica; Times New Roman ≈ Times).</summary>
    public static double MeasureStandard(string standardFont, string text, double size)
    {
        var family = standardFont.StartsWith("Times", StringComparison.Ordinal) ? "Times New Roman"
            : standardFont.StartsWith("Courier", StringComparison.Ordinal) ? "Courier New" : "Arial";
        var bold = standardFont.Contains("Bold", StringComparison.Ordinal);
        var italic = standardFont.Contains("Italic", StringComparison.Ordinal) || standardFont.Contains("Oblique", StringComparison.Ordinal);
        var typeface = new Typeface(new FontFamily(family), italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
        if (!typeface.TryGetGlyphTypeface(out var glyphs)) return text.Length * size * 0.5;
        double width = 0;
        foreach (var c in text)
            width += glyphs.CharacterToGlyphMap.TryGetValue(c, out var g) ? glyphs.AdvanceWidths[g] : 0.5;
        return width * size;
    }

    public static List<string> Wrap(string text, string standardFont, double size, double maxWidth)
    {
        var result = new List<string>();
        foreach (var paragraph in text.Replace("\r", "").Split('\n'))
        {
            var line = "";
            foreach (var word in paragraph.Split(' '))
            {
                var candidate = line.Length == 0 ? word : line + " " + word;
                if (line.Length > 0 && MeasureStandard(standardFont, candidate, size) > maxWidth)
                {
                    result.Add(line);
                    line = word;
                }
                else line = candidate;
            }
            result.Add(line);
        }
        return result;
    }
}
