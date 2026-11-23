using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.WindowsRuntime;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;

namespace NovaOffice.Pdf.Conversion;

/// <summary>
/// Conversiones de PDF a los formatos de la suite. Reconstruyen la estructura a partir del texto
/// (líneas, párrafos, títulos por tamaño de letra, columnas por posición). Un PDF no guarda la
/// estructura original, así que el resultado es una aproximación editable, no una copia exacta.
/// </summary>
public static class PdfConverters
{
    // ───────────────────────────── Word ─────────────────────────────

    public static byte[] ToDocx(PdfiumDocument doc, string title)
    {
        var model = WriterDocumentModel.CreateBlank();
        model.Document.Blocks.Clear();
        model.Title = title;
        var size = doc.GetPageSize(0);
        var shortSide = Math.Min(size.Width, size.Height);
        model.PageSetup.Paper = Math.Abs(shortSide - 595.3) < 6 ? PaperKind.A4 : PaperKind.Letter;
        model.PageSetup.Orientation = size.Width > size.Height ? PageOrientation.Landscape : PageOrientation.Portrait;

        var bodySize = BodySize(doc);
        for (var p = 0; p < doc.PageCount; p++)
        {
            var items = new List<(double Top, Block Block)>();
            var lines = TextLayout.Lines(doc.GetChars(p));
            foreach (var para in Paragraphs(lines))
            {
                var first = para[0];
                var text = string.Join(" ", para.Select(l => l.Text));
                var style = first.FontSize >= bodySize * 1.45 ? StyleSet.Heading1Id : first.FontSize >= bodySize * 1.18 && para.Count == 1 ? StyleSet.Heading2Id : StyleSet.NormalId;
                var paragraph = model.NewParagraph(style);
                var run = new Run(text);
                if (style == StyleSet.NormalId)
                {
                    run.FontSize = Units.PtToDip(Math.Round(first.FontSize * 2) / 2);
                    if (first.Bold) run.FontWeight = FontWeights.Bold;
                    if (first.Italic) run.FontStyle = FontStyles.Italic;
                    if (first.Color.R + first.Color.G + first.Color.B > 60) run.Foreground = new SolidColorBrush(Color.FromRgb(first.Color.R, first.Color.G, first.Color.B));
                }
                paragraph.Inlines.Add(run);
                items.Add((first.Box.Top, paragraph));
            }
            foreach (var image in PdfiumEditing.ListObjects(doc, p).Where(o => o.Kind == PdfObjectKind.Image && o.Bounds.Width >= 30 && o.Bounds.Height >= 30))
            {
                if (PdfiumExtraction.GetImage(doc, p, image.Index) is not { } bitmap) continue;
                var png = PdfiumExtraction.Png(bitmap);
                var width = Math.Min(image.Bounds.Width / 0.75, model.PageSetup.ContentWidth);
                var height = width * image.Bounds.Height / Math.Max(1, image.Bounds.Width);
                var paragraph = model.NewParagraph(StyleSet.NormalId);
                paragraph.Inlines.Add(Writer.IO.ImageFactory.CreateInline(png, "image/png", width, height));
                items.Add((image.Bounds.Top, paragraph));
            }
            var ordered = items.OrderBy(i => i.Top).Select(i => i.Block).ToList();
            if (ordered.Count == 0) ordered.Add(model.NewParagraph(StyleSet.NormalId));
            if (p > 0) ordered[0].BreakPageBefore = true;
            foreach (var block in ordered) model.Document.Blocks.Add(block);
        }
        return DocxWriter.ToBytes(model);
    }

    /// <summary>Tamaño de letra más frecuente (el del cuerpo del texto).</summary>
    private static double BodySize(PdfiumDocument doc)
    {
        var counts = new Dictionary<double, int>();
        for (var p = 0; p < Math.Min(doc.PageCount, 10); p++)
            foreach (var c in doc.GetChars(p))
                if (!char.IsWhiteSpace(c.Value) && c.FontSize > 1)
                    counts[Math.Round(c.FontSize)] = counts.GetValueOrDefault(Math.Round(c.FontSize)) + 1;
        return counts.Count == 0 ? 11 : counts.MaxBy(kv => kv.Value).Key;
    }

    /// <summary>Une líneas consecutivas del mismo bloque en párrafos.</summary>
    private static List<List<TextLine>> Paragraphs(List<TextLine> lines)
    {
        var result = new List<List<TextLine>>();
        List<TextLine>? current = null;
        var right = lines.Count == 0 ? 0 : lines.Max(l => l.Box.Right);
        foreach (var line in lines)
        {
            if (current is { Count: > 0 })
            {
                var last = current[^1];
                var gap = line.Box.Top - last.Box.Bottom;
                var continues = gap >= -2 && gap < last.Box.Height * 0.9
                                && Math.Abs(line.FontSize - last.FontSize) < 1
                                && line.Bold == last.Bold
                                && Math.Abs(line.Box.Left - current[0].Box.Left) < last.FontSize * 2.5
                                && last.Box.Right > right - last.FontSize * 8;
                if (!continues) current = null;
            }
            if (current is null)
            {
                current = new List<TextLine>();
                result.Add(current);
            }
            current.Add(line);
        }
        return result;
    }

    // ───────────────────────────── Excel ─────────────────────────────

    public static byte[] ToXlsx(PdfiumDocument doc, string title)
    {
        var wb = new Workbook { Title = title };
        for (var p = 0; p < doc.PageCount; p++)
        {
            var sheet = new Worksheet($"Página {p + 1}");
            wb.Sheets.Add(sheet);
            var lines = TextLayout.Lines(doc.GetChars(p));
            var columns = ColumnStarts(lines);
            var row = 0;
            double? lastBottom = null;
            foreach (var line in lines)
            {
                if (lastBottom is { } lb && line.Box.Top - lb > line.Box.Height * 1.2) row++; // línea en blanco: separa bloques
                lastBottom = line.Box.Bottom;
                var cells = new Dictionary<int, List<string>>();
                foreach (var (text, box) in line.Words)
                {
                    var col = 0;
                    for (var c = 0; c < columns.Count; c++)
                        if (box.Left >= columns[c] - 4) col = c;
                    if (!cells.TryGetValue(col, out var list)) cells[col] = list = new List<string>();
                    list.Add(text);
                }
                foreach (var (col, words) in cells)
                {
                    var text = string.Join(" ", words);
                    var cell = new Cell { Value = ParseNumber(text) is { } number ? number : text };
                    if (line.Bold) cell.Style = cell.Style with { Bold = true };
                    sheet.Set(new CellRef(row, col), cell);
                }
                row++;
            }
            for (var c = 0; c < columns.Count; c++)
            {
                var next = c + 1 < columns.Count ? columns[c + 1] : columns[c] + 120;
                sheet.ColumnWidths[c] = Math.Clamp((next - columns[c]) * 1.25, 50, 360);
            }
        }
        if (wb.Sheets.Count == 0) wb.Sheets.Add(new Worksheet("Hoja1"));
        wb.Engine.RecalculateAll();
        return XlsxWriter.ToBytes(wb);
    }

    /// <summary>Inicios de columna: posiciones horizontales donde empiezan palabras en muchas líneas.</summary>
    private static List<double> ColumnStarts(List<TextLine> lines)
    {
        var lefts = lines.SelectMany(l => l.Words.Select((w, i) => (Left: w.Box.Left, First: i == 0, Gap: i == 0 ? 999 : w.Box.Left - l.Words[i - 1].Box.Right, Size: l.FontSize)))
            .Where(w => w.First || w.Gap > w.Size * 1.2) // sólo palabras separadas por un hueco amplio
            .Select(w => w.Left).OrderBy(x => x).ToList();
        var starts = new List<double>();
        foreach (var x in lefts)
            if (starts.Count == 0 || x - starts[^1] > 14) starts.Add(x);
        return starts.Count == 0 ? new List<double> { 0 } : starts;
    }

    internal static double? ParseNumber(string text)
    {
        var t = text.Trim().Replace("RD$", "").Replace("US$", "").Replace("$", "").Replace("€", "").Replace(" ", "");
        var percent = t.EndsWith('%');
        if (percent) t = t[..^1];
        if (!Regex.IsMatch(t, @"^[-+(]?\d[\d.,]*\)?$")) return null;
        var negative = t.StartsWith('(') && t.EndsWith(')') || t.StartsWith('-');
        t = t.Trim('(', ')', '-', '+');
        var lastDot = t.LastIndexOf('.');
        var lastComma = t.LastIndexOf(',');
        // El separador decimal es el último que aparece con 1–2 cifras detrás; el otro es de miles.
        string normalized;
        if (lastDot >= 0 && lastComma >= 0) normalized = lastDot > lastComma ? t.Replace(",", "") : t.Replace(".", "").Replace(',', '.');
        else if (lastComma >= 0) normalized = t.Length - lastComma - 1 is 1 or 2 ? t.Replace(',', '.') : t.Replace(",", "");
        else if (lastDot >= 0) normalized = t.Length - lastDot - 1 == 3 && t.Count(c => c == '.') >= 1 && !t.StartsWith("0.") ? t.Replace(".", "") : t;
        else normalized = t;
        if (!double.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)) return null;
        if (negative) value = -value;
        return percent ? value / 100 : value;
    }

    // ───────────────────────────── PowerPoint ─────────────────────────────

    public static byte[] ToPptx(PdfiumDocument doc, byte[] bytes, string title)
    {
        var size = doc.GetPageSize(0);
        var presentation = new Presentation { SlideWidth = size.Width, SlideHeight = size.Height, Title = title };
        for (var p = 0; p < doc.PageCount; p++)
        {
            var slide = SlideFactory.Create(presentation, SlideLayout.Blank);
            slide.Elements.Clear();
            var page = doc.GetPageSize(p);
            var sx = size.Width / page.Width;
            var sy = size.Height / page.Height;
            var background = PdfiumExtraction.RenderWithoutText(bytes, p, 2);
            slide.Elements.Add(new PictureElement
            {
                Name = "Fondo de la página",
                X = 0, Y = 0, Width = size.Width, Height = size.Height,
                Data = PdfiumExtraction.Png(background),
                ContentType = "image/png",
            });
            foreach (var para in Paragraphs(TextLayout.Lines(doc.GetChars(p))))
            {
                var box = para.Aggregate(Rect.Empty, (acc, l) => { acc.Union(l.Box); return acc; });
                var first = para[0];
                var shape = SlideFactory.TextBox(box.X * sx - 2, box.Y * sy - 2, box.Width * sx + 8, box.Height * sy + 4);
                shape.Text.InsetLeft = shape.Text.InsetRight = shape.Text.InsetTop = shape.Text.InsetBottom = 1;
                shape.Text.Paragraphs.Clear();
                shape.Text.Wrap = para.Count > 1;
                foreach (var line in para.Count > 1 ? new[] { string.Join(" ", para.Select(l => l.Text)) } : new[] { first.Text })
                    shape.Text.Paragraphs.Add(new TextParagraph
                    {
                        Runs =
                        {
                            new TextRun
                            {
                                Text = line,
                                Size = Math.Round(first.FontSize * sy * 2) / 2,
                                Bold = first.Bold,
                                Italic = first.Italic,
                                Color = $"#{first.Color.R:X2}{first.Color.G:X2}{first.Color.B:X2}",
                                Font = CleanFont(first.FontName),
                            },
                        },
                    });
                slide.Elements.Add(shape);
            }
            slide.EnsureIds();
            presentation.Slides.Add(slide);
        }
        return PptxWriter.ToBytes(presentation);
    }

    private static string? CleanFont(string name)
    {
        var n = name.Split('-', ',')[0].Replace("MT", "").Replace("PS", "").Trim();
        n = Regex.Replace(n, "(?<=[a-z])(?=[A-Z])", " ");
        return n.Length == 0 ? null : n switch { "Helvetica" => "Arial", "Times" or "Times Roman" or "Times New Roman" => "Times New Roman", "Courier" => "Courier New", _ => n };
    }

    // ───────────────────────────── OCR (Windows) ─────────────────────────────

    /// <summary>Idiomas de OCR instalados en Windows.</summary>
    public static IReadOnlyList<string> OcrLanguages() =>
        Windows.Media.Ocr.OcrEngine.AvailableRecognizerLanguages.Select(l => l.LanguageTag).ToList();

    /// <summary>
    /// Reconoce el texto de las páginas escaneadas con el OCR integrado de Windows (sin conexión) y
    /// lo añade como capa invisible: la página se ve igual, pero se puede buscar, seleccionar y copiar.
    /// Devuelve las palabras reconocidas por página (sirve también para convertir a texto editable).
    /// </summary>
    public static async Task<Dictionary<int, List<(string Text, Rect Box)>>> RecognizeAsync(PdfiumDocument doc, IEnumerable<int> pages, string? language, IProgress<int>? progress = null)
    {
        var lang = language ?? OcrLanguages().FirstOrDefault(l => l.StartsWith("es", StringComparison.OrdinalIgnoreCase)) ?? OcrLanguages().FirstOrDefault();
        if (lang is null) throw new NotSupportedException("Windows no tiene instalado ningún idioma de OCR. Añada el español o el inglés en Configuración > Hora e idioma > Idioma.");
        var engine = Windows.Media.Ocr.OcrEngine.TryCreateFromLanguage(new Windows.Globalization.Language(lang))
                     ?? throw new NotSupportedException($"No se pudo iniciar el OCR para {lang}.");
        var result = new Dictionary<int, List<(string, Rect)>>();
        var done = 0;
        foreach (var page in pages)
        {
            var size = doc.GetPageSize(page);
            var scale = Math.Min(300 / 72.0, (Windows.Media.Ocr.OcrEngine.MaxImageDimension - 10) / Math.Max(size.Width, size.Height));
            var (pixels, w, h, stride) = doc.RenderBgra(page, scale, annotations: false, printing: true, Colors.White);
            if (stride != w * 4)
            {
                var packed = new byte[w * h * 4];
                for (var y = 0; y < h; y++) Buffer.BlockCopy(pixels, y * stride, packed, y * w * 4, w * 4);
                pixels = packed;
            }
            using var bitmap = Windows.Graphics.Imaging.SoftwareBitmap.CreateCopyFromBuffer(pixels.AsBuffer(), Windows.Graphics.Imaging.BitmapPixelFormat.Bgra8, w, h, Windows.Graphics.Imaging.BitmapAlphaMode.Premultiplied);
            var ocr = await engine.RecognizeAsync(bitmap);
            var words = new List<(string, Rect)>();
            foreach (var line in ocr.Lines)
            foreach (var word in line.Words)
            {
                var r = word.BoundingRect;
                words.Add((word.Text, new Rect(r.X / scale, r.Y / scale, r.Width / scale, r.Height / scale)));
            }
            result[page] = words;
            progress?.Report(++done);
        }
        return result;
    }

    // ───────────────────────────── Escáner (WIA) ─────────────────────────────

    /// <summary>
    /// Abre el diálogo de digitalización de Windows (WIA) y devuelve la imagen, o null si se canceló.
    /// Lanza NotSupportedException si no hay escáner conectado.
    /// </summary>
    public static byte[]? Scan()
    {
        var type = Type.GetTypeFromProgID("WIA.CommonDialog") ?? throw new NotSupportedException("Windows Image Acquisition (WIA) no está disponible en este equipo.");
        dynamic dialog = Activator.CreateInstance(type)!;
        try
        {
            // 1 = escáner; 1 = color; formato JPEG.
            dynamic? image = dialog.ShowAcquireImage(1, 1, 0, "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}", false, true, false);
            if (image is null) return null;
            return (byte[])image.FileData.BinaryData;
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x80210015)
        {
            throw new NotSupportedException("No se encontró ningún escáner conectado.");
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x80210064)
        {
            return null; // el usuario canceló
        }
    }
}
