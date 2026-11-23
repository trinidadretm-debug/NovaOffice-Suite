using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using NovaOffice.Core.Modules;
using NovaOffice.Pdf.Engine.Writing;
using NovaOffice.Slides.Engine;

namespace NovaOffice.Slides.Rendering;

/// <summary>
/// "Guardar como PDF" de NovaSlides: diapositivas (una por página, a su tamaño), páginas de
/// notas o documento para el público con varias diapositivas por página. Todo vectorial,
/// con un marcador por diapositiva. Las diapositivas ocultas no se exportan.
/// </summary>
public static class SlidesPdfExport
{
    private const double Letter96W = 8.5 * 96, Letter96H = 11 * 96;

    public static byte[] Export(Presentation presentation, PdfExportOptions options, string title)
    {
        var builder = PdfExportBridge.CreateBuilder(options, title);
        var slides = presentation.Slides.Select((s, i) => (Slide: s, Number: i + 1)).Where(x => !x.Slide.Hidden).ToList();
        var baseName = Path.GetFileNameWithoutExtension(title);
        switch (options.SlidesLayout)
        {
            case "notes":
                foreach (var (slide, number) in slides)
                {
                    if (!options.InRange(number)) continue;
                    var page = Page(Letter96W, Letter96H);
                    var area = new Rect(60, 60, Letter96W - 120, Letter96H - 120);
                    var slideArea = Fit(presentation, new Rect(area.X, area.Y, area.Width, area.Height * 0.45));
                    Place(page, SlideRenderer.Build(slide, presentation), slideArea, presentation);
                    var notes = new TextBlock
                    {
                        Text = slide.Notes,
                        TextWrapping = TextWrapping.Wrap,
                        FontFamily = new FontFamily("Segoe UI"),
                        FontSize = 14,
                        Width = area.Width,
                        Foreground = Brushes.Black,
                    };
                    Canvas.SetLeft(notes, area.X);
                    Canvas.SetTop(notes, slideArea.Bottom + 28);
                    page.Children.Add(notes);
                    AddFooter(page, baseName, number.ToString(CultureInfo.InvariantCulture));
                    Add(builder, page, slide, options, number);
                }
                break;
            case "handouts":
            {
                var perPage = options.HandoutsPerPage is 1 or 2 or 3 or 4 or 6 or 9 ? options.HandoutsPerPage : 6;
                var (cols, rows) = perPage switch { 1 => (1, 1), 2 => (1, 2), 3 => (1, 3), 4 => (2, 2), 9 => (3, 3), _ => (2, 3) };
                var selected = slides.Where(x => options.InRange(x.Number)).ToList();
                for (var start = 0; start < selected.Count; start += perPage)
                {
                    var page = Page(Letter96W, Letter96H);
                    var area = new Rect(48, 72, Letter96W - 96, Letter96H - 120);
                    var cellW = area.Width / cols;
                    var cellH = area.Height / rows;
                    for (var k = 0; k < perPage && start + k < selected.Count; k++)
                    {
                        var cell = new Rect(area.X + k % cols * cellW + 10, area.Y + k / cols * cellH + 10, cellW - 20, cellH - 20);
                        Place(page, SlideRenderer.Build(selected[start + k].Slide, presentation), Fit(presentation, cell), presentation);
                    }
                    var header = new TextBlock { Text = baseName, FontFamily = new FontFamily("Segoe UI"), FontSize = 12, Foreground = Brushes.Gray };
                    Canvas.SetLeft(header, 48);
                    Canvas.SetTop(header, 36);
                    page.Children.Add(header);
                    AddFooter(page, "", (start / perPage + 1).ToString(CultureInfo.InvariantCulture));
                    var index = builder.PageCount;
                    Finish(page);
                    builder.AddPage(page, new Size(page.Width, page.Height));
                    if (options.Bookmarks)
                        for (var k = 0; k < perPage && start + k < selected.Count; k++)
                            builder.AddBookmark(Title(selected[start + k].Slide, selected[start + k].Number), 1, index, 0);
                }
                break;
            }
            default:
            {
                // Una diapositiva por página: 960 × 540 pt para 16:9, igual que PowerPoint.
                var w = presentation.SlideWidth / 0.75;
                var h = presentation.SlideHeight / 0.75;
                foreach (var (slide, number) in slides)
                {
                    if (!options.InRange(number)) continue;
                    var page = Page(w, h);
                    Place(page, SlideRenderer.Build(slide, presentation), new Rect(0, 0, w, h), presentation);
                    Add(builder, page, slide, options, number);
                }
                break;
            }
        }
        return builder.ToBytes();
    }

    private static string Title(Slide slide, int number) =>
        slide.TitleText.Length > 0 ? $"{number}. {slide.TitleText}" : $"Diapositiva {number}";

    private static void Add(PdfDocumentBuilder builder, Canvas page, Slide slide, PdfExportOptions options, int number)
    {
        Finish(page);
        builder.AddPage(page, new Size(page.Width, page.Height));
        if (options.Bookmarks) builder.AddBookmark(Title(slide, number), 1, builder.PageCount - 1, 0);
    }

    private static Canvas Page(double w, double h) => new() { Width = w, Height = h, Background = Brushes.White };

    private static Rect Fit(Presentation presentation, Rect area)
    {
        var ratio = presentation.SlideWidth / presentation.SlideHeight;
        var w = Math.Min(area.Width, area.Height * ratio);
        var h = w / ratio;
        return new Rect(area.X + (area.Width - w) / 2, area.Y + (area.Height - h) / 2, w, h);
    }

    private static void Place(Canvas page, FrameworkElement slide, Rect target, Presentation presentation)
    {
        var scale = target.Width / presentation.SlideWidth;
        var host = new Border { Child = slide, LayoutTransform = new ScaleTransform(scale, scale) };
        Canvas.SetLeft(host, target.X);
        Canvas.SetTop(host, target.Y);
        page.Children.Add(host);
        if (target.X > 0 || target.Y > 0)
        {
            var frame = new System.Windows.Shapes.Rectangle { Width = target.Width, Height = target.Height, Stroke = Brushes.Gray, StrokeThickness = 0.75 };
            Canvas.SetLeft(frame, target.X);
            Canvas.SetTop(frame, target.Y);
            page.Children.Add(frame);
        }
    }

    private static void AddFooter(Canvas page, string left, string right)
    {
        var footer = new TextBlock { Text = right, FontFamily = new FontFamily("Segoe UI"), FontSize = 11, Foreground = Brushes.Gray };
        footer.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Canvas.SetLeft(footer, page.Width - 48 - footer.DesiredSize.Width);
        Canvas.SetTop(footer, page.Height - 40);
        page.Children.Add(footer);
        if (left.Length == 0) return;
        var name = new TextBlock { Text = left, FontFamily = new FontFamily("Segoe UI"), FontSize = 11, Foreground = Brushes.Gray };
        Canvas.SetLeft(name, 48);
        Canvas.SetTop(name, page.Height - 40);
        page.Children.Add(name);
    }

    private static void Finish(Canvas page)
    {
        TextOptions.SetTextFormattingMode(page, TextFormattingMode.Ideal);
        page.Measure(new Size(page.Width, page.Height));
        page.Arrange(new Rect(0, 0, page.Width, page.Height));
        page.UpdateLayout();
    }
}
