using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using Path = System.Windows.Shapes.Path;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.Engine.Writing;

namespace NovaOffice.Pdf.Tests;

public class WriterTests
{
    internal static FrameworkElement SamplePage()
    {
        var canvas = new Canvas { Width = 816, Height = 1056, Background = Brushes.White };
        var title = new TextBlock { Text = "Informe anual — señor García", FontFamily = new FontFamily("Calibri"), FontSize = 32, FontWeight = FontWeights.Bold, Foreground = new SolidColorBrush(Color.FromRgb(0x2B, 0x57, 0x9A)) };
        Canvas.SetLeft(title, 72);
        Canvas.SetTop(title, 72);
        canvas.Children.Add(title);
        var body = new TextBlock { Text = "Ventas de noviembre: RD$ 1.250.000, ¿qué tal? Visite https://example.org", FontFamily = new FontFamily("Georgia"), FontSize = 16, FontStyle = FontStyles.Italic, TextWrapping = TextWrapping.Wrap, Width = 600 };
        Canvas.SetLeft(body, 72);
        Canvas.SetTop(body, 140);
        canvas.Children.Add(body);
        var rect = new Rectangle { Width = 200, Height = 100, Fill = new LinearGradientBrush(Colors.Orange, Colors.Crimson, 0), Stroke = Brushes.Black, StrokeThickness = 2, RadiusX = 12, RadiusY = 12, StrokeDashArray = new DoubleCollection { 2, 1 } };
        Canvas.SetLeft(rect, 72);
        Canvas.SetTop(rect, 220);
        canvas.Children.Add(rect);
        var ellipse = new Ellipse { Width = 120, Height = 80, Fill = new RadialGradientBrush(Colors.White, Colors.SeaGreen), Opacity = 0.6 };
        Canvas.SetLeft(ellipse, 320);
        Canvas.SetTop(ellipse, 220);
        canvas.Children.Add(ellipse);
        var path = new Path { Data = Geometry.Parse("M 500,240 A 50,30 30 1 1 600,300 Q 650,250 700,320 Z"), Stroke = Brushes.Navy, StrokeThickness = 3, Fill = new SolidColorBrush(Color.FromArgb(128, 0, 0, 255)) };
        canvas.Children.Add(path);
        var pixels = new byte[64 * 64 * 4];
        for (var i = 0; i < pixels.Length; i += 4) { pixels[i] = (byte)(i % 255); pixels[i + 1] = 120; pixels[i + 2] = (byte)(255 - i % 255); pixels[i + 3] = (byte)(i < pixels.Length / 2 ? 255 : 128); }
        var image = new Image { Source = BitmapSource.Create(64, 64, 96, 96, PixelFormats.Bgra32, null, pixels, 256), Width = 128, Height = 128 };
        Canvas.SetLeft(image, 72);
        Canvas.SetTop(image, 360);
        canvas.Children.Add(image);
        var shadow = new Border { Width = 100, Height = 40, Background = Brushes.Gold, Effect = new System.Windows.Media.Effects.DropShadowEffect() };
        Canvas.SetLeft(shadow, 300);
        Canvas.SetTop(shadow, 380);
        canvas.Children.Add(shadow);
        canvas.Measure(new Size(816, 1056));
        canvas.Arrange(new Rect(0, 0, 816, 1056));
        canvas.UpdateLayout();
        return canvas;
    }

    [Fact]
    public void Pagina_wpf_se_convierte_en_pdf_con_texto_real()
    {
        Sta.Run(() =>
        {
            var builder = new PdfDocumentBuilder(new PdfBuildOptions { Title = "Prueba", Author = "Equipo" });
            builder.AddPage(SamplePage(), new Size(816, 1056));
            builder.AddPage(SamplePage(), new Size(1056, 816));
            var found = builder.FindText(0, "señor García");
            Assert.NotNull(found);
            builder.AddBookmark("Informe", 1, 0, found!.Value.Rects[0].Top);
            builder.AddBookmark("Detalle", 2, 1, 200);
            var link = builder.FindText(0, "https://example.org");
            Assert.NotNull(link);
            builder.AddUriLink(0, link!.Value.Rects[0], "https://example.org");
            builder.AddNote(0, new Point(700, 100), "Ana", "Revisar las cifras");
            var bytes = builder.ToBytes();

            using var doc = PdfiumDocument.Load(bytes);
            Assert.Equal(2, doc.PageCount);
            var size = doc.GetPageSize(0);
            Assert.Equal(612, size.Width, 1);
            Assert.Equal(792, size.Height, 1);
            Assert.Equal(792, doc.GetPageSize(1).Width, 1);
            var text = doc.GetPageText(0);
            Assert.Contains("Informe anual", text);
            Assert.Contains("señor García", text);
            Assert.Contains("RD$ 1.250.000", text);
            Assert.Contains("¿qué tal?", text);

            // La posición del texto coincide con la del diseño (72 DIP = 54 pt desde la izquierda).
            var chars = doc.GetChars(0);
            var first = chars.First(c => c.Value == 'I');
            Assert.InRange(first.Box.Left, 52, 58);
            Assert.True(first.Bold);

            var bookmarks = doc.GetBookmarks();
            Assert.Equal("Informe", bookmarks[0].Title);
            Assert.Equal(0, bookmarks[0].PageIndex);
            Assert.Equal("Detalle", bookmarks[0].Children[0].Title);
            Assert.Equal(1, bookmarks[0].Children[0].PageIndex);

            var linkRect = link.Value.Rects[0];
            var hit = doc.GetLinkAt(0, new Point((linkRect.Left + linkRect.Right) / 2 * 0.75, (linkRect.Top + linkRect.Bottom) / 2 * 0.75));
            Assert.Equal("https://example.org/", hit?.Uri);

            var image = doc.Render(0, 1);
            Assert.Equal(612, image.PixelWidth);
            Assert.True(CountNonWhite(image) > 2000);

            var search = doc.Search("garcía", matchCase: false, wholeWord: false);
            Assert.Equal(2, search.Count);
        });
    }

    internal static int CountNonWhite(BitmapSource image)
    {
        var converted = new FormatConvertedBitmap(image, PixelFormats.Bgra32, null, 0);
        var pixels = new byte[converted.PixelWidth * converted.PixelHeight * 4];
        converted.CopyPixels(pixels, converted.PixelWidth * 4, 0);
        var count = 0;
        for (var i = 0; i < pixels.Length; i += 4)
            if (pixels[i] < 240 || pixels[i + 1] < 240 || pixels[i + 2] < 240) count++;
        return count;
    }

    [Fact]
    public void PdfA_incluye_perfil_de_color_metadatos_y_fuentes_incrustadas()
    {
        Sta.Run(() =>
        {
            var builder = new PdfDocumentBuilder(new PdfBuildOptions { PdfA = true, Title = "Archivo", Author = "NovaOffice" });
            builder.AddPage(SamplePage(), new Size(816, 1056));
            var bytes = builder.ToBytes();
            var text = Encoding.Latin1.GetString(bytes);
            Assert.StartsWith("%PDF-1.7\n%", text);
            Assert.Contains("/OutputIntents", text);
            Assert.Contains("/GTS_PDFA1", text);
            Assert.Contains("<pdfaid:part>2</pdfaid:part>", text);
            Assert.Contains("<pdfaid:conformance>B</pdfaid:conformance>", text);
            Assert.Contains("/FontFile2", text);
            Assert.DoesNotContain("/Encrypt", text);
            Assert.Contains("/ID [<", text);
            Assert.EndsWith("%%EOF\n", text);

            // Metadatos XMP y diccionario /Info coherentes (requisito de PDF/A).
            Assert.Contains("<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">Archivo</rdf:li>", text);
            Assert.Contains("/Title <FEFF", text);

            // Las fuentes incrustadas son subconjuntos pequeños.
            Assert.True(bytes.Length < 400_000, $"PDF demasiado grande: {bytes.Length}");

            using var doc = PdfiumDocument.Load(bytes);
            Assert.Contains("Informe anual", doc.GetPageText(0));
            Assert.Equal("Archivo", doc.GetMetadata("Title"));

            // PDFsharp (analizador independiente) también lo abre.
            using var ms = new MemoryStream(bytes);
            var sharp = PdfSharp.Pdf.IO.PdfReader.Open(ms, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import);
            Assert.Equal(1, sharp.PageCount);
        });
    }

    [Fact]
    public void Perfil_srgb_es_valido()
    {
        var icc = PdfA.SrgbProfile();
        Assert.Equal(icc.Length, (icc[0] << 24) | (icc[1] << 16) | (icc[2] << 8) | icc[3]);
        Assert.Equal("acsp", Encoding.ASCII.GetString(icc, 36, 4));
        Assert.Equal("mntr", Encoding.ASCII.GetString(icc, 12, 4));
        Assert.Equal("RGB ", Encoding.ASCII.GetString(icc, 16, 4));
        Assert.Equal(9, (icc[128] << 24) | (icc[129] << 16) | (icc[130] << 8) | icc[131]);
    }

    [Fact]
    public void Arcos_se_convierten_en_curvas_que_terminan_en_su_punto()
    {
        var arc = new ArcSegment(new Point(100, 0), new Size(50, 50), 0, false, SweepDirection.Clockwise, true);
        var curves = PageRenderer.ArcToBeziers(new Point(0, 0), arc);
        Assert.Equal(2, curves.Count);
        Assert.Equal(new Point(100, 0), curves[^1].Item3);
        Assert.InRange(curves[0].Item3.Y, -50.01, -49.99); // pasa por arriba (sentido horario en pantalla)
    }

    [Fact]
    public void Numeros_pdf_usan_punto_decimal()
    {
        var previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo("es-DO");
        try
        {
            Assert.Equal("1.5", PdfSyntax.Num(1.5));
            Assert.Equal("-0.25", PdfSyntax.Num(-0.25));
            Assert.Equal("0", PdfSyntax.Num(-0.00001));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }
}
