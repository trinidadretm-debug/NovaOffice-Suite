using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.Pdf.Engine.Pdfium;

public sealed record WatermarkOptions(
    string Text,
    double FontSize = 72,
    string Font = "Helvetica-Bold",
    Color? Color = null,
    double Opacity = 0.25,
    double Angle = 45,
    bool Behind = false,
    byte[]? Image = null,
    double ImageWidthFraction = 0.5);

/// <summary>Textos de encabezado y pie. Admiten {n} (página), {total}, {fecha} y {archivo}.</summary>
public sealed record HeaderFooterOptions(
    string HeaderLeft = "",
    string HeaderCenter = "",
    string HeaderRight = "",
    string FooterLeft = "",
    string FooterCenter = "",
    string FooterRight = "",
    double FontSize = 10,
    string Font = "Helvetica",
    Color? Color = null,
    double Margin = 28,
    int StartNumber = 1);

/// <summary>Marca de agua, encabezados, pies y numeración de páginas como contenido real de la página.</summary>
public static unsafe class PdfStamper
{
    public static void AddWatermark(PdfiumDocument doc, WatermarkOptions options, IEnumerable<int> pages)
    {
        BitmapSource? image = options.Image is { Length: > 0 } ? PdfiumEditing.Decode(options.Image) : null;
        byte[]? imagePixels = null;
        int iw = 0, ih = 0;
        if (image is not null)
        {
            // La transparencia de la marca de agua se lleva al canal alfa de la imagen.
            var converted = new FormatConvertedBitmap(image, PixelFormats.Bgra32, null, 0);
            iw = converted.PixelWidth;
            ih = converted.PixelHeight;
            imagePixels = new byte[iw * ih * 4];
            converted.CopyPixels(imagePixels, iw * 4, 0);
            for (var i = 3; i < imagePixels.Length; i += 4) imagePixels[i] = (byte)(imagePixels[i] * Math.Clamp(options.Opacity, 0, 1));
        }
        var color = options.Color ?? Colors.Gray;
        var alpha = (uint)Math.Round(Math.Clamp(options.Opacity, 0.02, 1) * 255);
        foreach (var index in pages)
        {
            lock (Pdfium.Sync)
            {
                using var page = doc.OpenPage(index);
                var size = new Size(Native.FPDF_GetPageWidthF(page.Page), Native.FPDF_GetPageHeightF(page.Page));
                var center = new Point(size.Width / 2, size.Height / 2);
                IntPtr obj;
                if (imagePixels is not null)
                {
                    obj = Native.FPDFPageObj_NewImageObj(doc.Handle);
                    var p = page.Page;
                    fixed (byte* px = imagePixels)
                    {
                        var bitmap = Native.FPDFBitmap_CreateEx(iw, ih, Native.FPDFBitmap_BGRA, (IntPtr)px, iw * 4);
                        try { Native.FPDFImageObj_SetBitmap(&p, 1, obj, bitmap); }
                        finally { Native.FPDFBitmap_Destroy(bitmap); }
                    }
                    var w = size.Width * Math.Clamp(options.ImageWidthFraction, 0.05, 1);
                    var h = w * ih / Math.Max(1, iw);
                    var rect = new Rect(center.X - w / 2, center.Y - h / 2, w, h);
                    var p0 = PdfiumDocument.ToPdf(page.Page, rect.BottomLeft);
                    var p1 = PdfiumDocument.ToPdf(page.Page, rect.BottomRight);
                    var p3 = PdfiumDocument.ToPdf(page.Page, rect.TopLeft);
                    Native.FPDFImageObj_SetMatrix(obj, p1.X - p0.X, p1.Y - p0.Y, p3.X - p0.X, p3.Y - p0.Y, p0.X, p0.Y);
                }
                else
                {
                    var width = PdfAnnotator.MeasureStandard(options.Font, options.Text, options.FontSize);
                    fixed (byte* name = Pdfium.Ascii(options.Font)) obj = Native.FPDFPageObj_NewTextObj(doc.Handle, name, (float)options.FontSize);
                    Native.FPDFText_SetText(obj, options.Text);
                    Native.FPDFPageObj_SetFillColor(obj, color.R, color.G, color.B, alpha);
                    // Centrado y girado alrededor del centro de la página vista.
                    var angle = options.Angle * Math.PI / 180;
                    var dir = new Vector(Math.Cos(angle), -Math.Sin(angle));
                    var normal = new Vector(-dir.Y, dir.X);
                    var baseline = center - dir * (width / 2) + normal * (options.FontSize * 0.35);
                    var origin = PdfiumDocument.ToPdf(page.Page, baseline);
                    var right = PdfiumDocument.ToPdf(page.Page, baseline + dir) - origin;
                    var up = PdfiumDocument.ToPdf(page.Page, baseline - normal) - origin;
                    Native.FPDFPageObj_Transform(obj, right.X, right.Y, up.X, up.Y, origin.X, origin.Y);
                }
                if (options.Behind) Native.FPDFPage_InsertObjectAtIndex(page.Page, obj, 0);
                else Native.FPDFPage_InsertObject(page.Page, obj);
                Native.FPDFPage_GenerateContent(page.Page);
            }
        }
    }

    public static void AddHeaderFooter(PdfiumDocument doc, HeaderFooterOptions options, IReadOnlyList<int> pages, string fileName)
    {
        var total = doc.PageCount;
        var color = options.Color ?? Colors.DimGray;
        var date = DateTime.Now.ToString("d", CultureInfo.GetCultureInfo("es-DO"));
        for (var k = 0; k < pages.Count; k++)
        {
            var index = pages[k];
            string Resolve(string template) => template
                .Replace("{n}", (options.StartNumber + k).ToString(CultureInfo.InvariantCulture))
                .Replace("{total}", (options.StartNumber + pages.Count - 1).ToString(CultureInfo.InvariantCulture))
                .Replace("{paginas}", total.ToString(CultureInfo.InvariantCulture))
                .Replace("{fecha}", date)
                .Replace("{archivo}", fileName);
            lock (Pdfium.Sync)
            {
                using var page = doc.OpenPage(index);
                var size = new Size(Native.FPDF_GetPageWidthF(page.Page), Native.FPDF_GetPageHeightF(page.Page));
                var top = options.Margin + options.FontSize * 0.8;
                var bottom = size.Height - options.Margin;
                Place(Resolve(options.HeaderLeft), 0, top);
                Place(Resolve(options.HeaderCenter), 1, top);
                Place(Resolve(options.HeaderRight), 2, top);
                Place(Resolve(options.FooterLeft), 0, bottom);
                Place(Resolve(options.FooterCenter), 1, bottom);
                Place(Resolve(options.FooterRight), 2, bottom);
                Native.FPDFPage_GenerateContent(page.Page);

                void Place(string text, int column, double baselineY)
                {
                    if (string.IsNullOrWhiteSpace(text)) return;
                    var width = PdfAnnotator.MeasureStandard(options.Font, text, options.FontSize);
                    var x = column switch
                    {
                        0 => options.Margin,
                        1 => (size.Width - width) / 2,
                        _ => size.Width - options.Margin - width,
                    };
                    IntPtr obj;
                    fixed (byte* name = Pdfium.Ascii(options.Font)) obj = Native.FPDFPageObj_NewTextObj(doc.Handle, name, (float)options.FontSize);
                    Native.FPDFText_SetText(obj, text);
                    Native.FPDFPageObj_SetFillColor(obj, color.R, color.G, color.B, 255);
                    var baseline = new Point(x, baselineY);
                    var origin = PdfiumDocument.ToPdf(page.Page, baseline);
                    var right = PdfiumDocument.ToPdf(page.Page, new Point(x + 1, baselineY)) - origin;
                    var up = PdfiumDocument.ToPdf(page.Page, new Point(x, baselineY - 1)) - origin;
                    Native.FPDFPageObj_Transform(obj, right.X, right.Y, up.X, up.Y, origin.X, origin.Y);
                    Native.FPDFPage_InsertObject(page.Page, obj);
                }
            }
        }
    }
}
