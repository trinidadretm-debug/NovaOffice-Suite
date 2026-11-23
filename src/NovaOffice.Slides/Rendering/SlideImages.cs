using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using NovaOffice.Core.Storage;
using NovaOffice.Slides.Engine;

namespace NovaOffice.Slides.Rendering;

/// <summary>Convierte diapositivas en imágenes (miniaturas, vista del moderador, exportación PNG, portadas).</summary>
public static class SlideImages
{
    public static BitmapSource Render(Slide slide, Presentation presentation, int pixelWidth)
    {
        var visual = SlideRenderer.Build(slide, presentation);
        return RenderElement(visual, presentation.SlideWidth, presentation.SlideHeight, pixelWidth);
    }

    public static BitmapSource RenderElement(FrameworkElement visual, double width, double height, int pixelWidth)
    {
        var scale = pixelWidth / width;
        var pixelHeight = Math.Max(1, (int)Math.Round(height * scale));
        var host = new Border { Child = visual, LayoutTransform = new ScaleTransform(scale, scale) };
        host.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        host.Arrange(new Rect(0, 0, width * scale, height * scale));
        host.UpdateLayout();
        var bitmap = new RenderTargetBitmap(pixelWidth, pixelHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(host);
        bitmap.Freeze();
        host.Child = null;
        return bitmap;
    }

    public static byte[] Png(BitmapSource source)
    {
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(source));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    /// <summary>Guarda una diapositiva como PNG con escritura atómica.</summary>
    public static async Task ExportPngAsync(Slide slide, Presentation presentation, string path, int pixelWidth = 1920)
    {
        var bytes = Png(Render(slide, presentation, pixelWidth));
        await AtomicFileWriter.WriteAllBytesAsync(path, bytes, CancellationToken.None);
    }

    /// <summary>Portada genérica de un video o audio (degradado oscuro con el nombre del archivo).</summary>
    public static byte[] MediaPoster(MediaKind kind, string fileName, string accentHex)
    {
        var accent = ((SolidColorBrush)SlideRenderer.Brush(accentHex)).Color;
        FrameworkElement visual;
        if (kind == MediaKind.Video)
        {
            var grid = new Grid
            {
                Width = 480, Height = 270,
                Background = new LinearGradientBrush(Color.FromRgb(0x1C, 0x1E, 0x24), Color.FromRgb(0x34, 0x37, 0x40), 45),
            };
            grid.Children.Add(new TextBlock
            {
                Text = "", FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), FontSize = 64,
                Foreground = new SolidColorBrush(Color.FromArgb(0x50, 0xFF, 0xFF, 0xFF)), HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 0, 40),
            });
            grid.Children.Add(new TextBlock
            {
                Text = fileName, Foreground = Brushes.White, FontSize = 16, FontFamily = new FontFamily("Segoe UI"),
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(16, 0, 16, 22),
                TextTrimming = TextTrimming.CharacterEllipsis,
            });
            grid.Children.Add(new Border { Height = 6, VerticalAlignment = VerticalAlignment.Bottom, Background = new SolidColorBrush(accent) });
            visual = grid;
        }
        else
        {
            var grid = new Grid { Width = 128, Height = 128 };
            grid.Children.Add(new Border { CornerRadius = new CornerRadius(64), Background = new SolidColorBrush(accent) });
            grid.Children.Add(new TextBlock
            {
                Text = "", FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), FontSize = 60, Foreground = Brushes.White,
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
            });
            visual = grid;
        }
        return Png(RenderElement(visual, visual.Width, visual.Height, (int)visual.Width));
    }

    /// <summary>Dibuja un icono (glifo de Segoe Fluent Icons) como PNG transparente.</summary>
    public static byte[] Icon(string glyph, string colorHex, int size = 512)
    {
        var text = new TextBlock
        {
            Text = glyph,
            FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"),
            FontSize = size * 0.82,
            Foreground = SlideRenderer.Brush(colorHex),
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center,
        };
        var grid = new Grid { Width = size, Height = size, Background = Brushes.Transparent };
        grid.Children.Add(text);
        return Png(RenderElement(grid, size, size, size));
    }
}
