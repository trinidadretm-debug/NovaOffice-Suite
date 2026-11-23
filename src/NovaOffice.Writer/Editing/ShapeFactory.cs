using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace NovaOffice.Writer.Editing;

public enum ShapeKind { Rectangle, RoundedRectangle, Ellipse, Triangle, Arrow, Line, Star }

/// <summary>
/// Forma insertada en el texto. En el .docx se guarda como imagen PNG (Word la ve igual)
/// y la descripción alternativa lleva los datos para volver a editarla como forma en NovaWriter.
/// </summary>
public sealed record ShapeData(ShapeKind Kind, string Fill, string Stroke, double Width, double Height)
{
    private const string Prefix = "novashape:";

    public string Encode() => string.Create(CultureInfo.InvariantCulture,
        $"{Prefix}{Kind};{Fill};{Stroke};{Width:0.##};{Height:0.##}");

    public static ShapeData? TryDecode(string? text)
    {
        if (text is null || !text.StartsWith(Prefix, StringComparison.Ordinal)) return null;
        var parts = text[Prefix.Length..].Split(';');
        if (parts.Length != 5 || !Enum.TryParse<ShapeKind>(parts[0], out var kind)) return null;
        if (!double.TryParse(parts[3], NumberStyles.Float, CultureInfo.InvariantCulture, out var w)) return null;
        if (!double.TryParse(parts[4], NumberStyles.Float, CultureInfo.InvariantCulture, out var h)) return null;
        return new ShapeData(kind, parts[1], parts[2], w, h);
    }
}

public static class ShapeFactory
{
    public static readonly IReadOnlyList<(ShapeKind Kind, string Name, string Glyph)> Catalog = new[]
    {
        (ShapeKind.Rectangle, "Rectángulo", ""),
        (ShapeKind.RoundedRectangle, "Rectángulo redondeado", ""),
        (ShapeKind.Ellipse, "Elipse", ""),
        (ShapeKind.Triangle, "Triángulo", ""),
        (ShapeKind.Arrow, "Flecha", ""),
        (ShapeKind.Line, "Línea", ""),
        (ShapeKind.Star, "Estrella", ""),
    };

    public static FrameworkElement Create(ShapeData data)
    {
        var fill = Brush(data.Fill);
        var stroke = Brush(data.Stroke);
        var path = new System.Windows.Shapes.Path
        {
            Data = Geometry(data.Kind, data.Width, data.Height),
            Fill = data.Kind == ShapeKind.Line ? null : fill,
            Stroke = stroke,
            StrokeThickness = data.Kind == ShapeKind.Line ? 3 : 1.5,
            Width = data.Width,
            Height = data.Height,
            Stretch = Stretch.None,
            Tag = data,
            Cursor = System.Windows.Input.Cursors.Arrow,
            SnapsToDevicePixels = true,
        };
        return path;
    }

    public static byte[] RenderPng(ShapeData data)
    {
        var element = Create(data);
        element.Measure(new Size(data.Width, data.Height));
        element.Arrange(new Rect(0, 0, data.Width, data.Height));
        const double scale = 2.0;
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(data.Width * scale), (int)Math.Ceiling(data.Height * scale),
            96 * scale, 96 * scale, PixelFormats.Pbgra32);
        bitmap.Render(element);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    private static Brush Brush(string hex)
    {
        try
        {
            var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
            b.Freeze();
            return b;
        }
        catch (FormatException)
        {
            return Brushes.SteelBlue;
        }
    }

    private static Geometry Geometry(ShapeKind kind, double w, double h)
    {
        const double p = 1.5; // margen para que el trazo no se recorte
        var r = new Rect(p, p, Math.Max(1, w - 2 * p), Math.Max(1, h - 2 * p));
        switch (kind)
        {
            case ShapeKind.Rectangle: return new RectangleGeometry(r);
            case ShapeKind.RoundedRectangle: return new RectangleGeometry(r, Math.Min(w, h) * 0.15, Math.Min(w, h) * 0.15);
            case ShapeKind.Ellipse: return new EllipseGeometry(r);
            case ShapeKind.Line: return new LineGeometry(new Point(r.Left, r.Bottom), new Point(r.Right, r.Top));
            case ShapeKind.Triangle:
                return Polygon(new Point(r.Left + r.Width / 2, r.Top), new Point(r.Right, r.Bottom), new Point(r.Left, r.Bottom));
            case ShapeKind.Arrow:
                var shaft = r.Height * 0.3;
                var head = r.Width * 0.35;
                var midY = r.Top + r.Height / 2;
                return Polygon(
                    new Point(r.Left, midY - shaft), new Point(r.Right - head, midY - shaft), new Point(r.Right - head, r.Top),
                    new Point(r.Right, midY), new Point(r.Right - head, r.Bottom), new Point(r.Right - head, midY + shaft),
                    new Point(r.Left, midY + shaft));
            default:
                var center = new Point(r.Left + r.Width / 2, r.Top + r.Height / 2);
                var points = new List<Point>();
                for (var i = 0; i < 10; i++)
                {
                    var angle = -Math.PI / 2 + i * Math.PI / 5;
                    var radius = i % 2 == 0 ? 1.0 : 0.45;
                    points.Add(new Point(center.X + Math.Cos(angle) * r.Width / 2 * radius,
                        center.Y + Math.Sin(angle) * r.Height / 2 * radius));
                }
                return Polygon(points.ToArray());
        }
    }

    private static Geometry Polygon(params Point[] points)
    {
        var geometry = new StreamGeometry();
        using (var ctx = geometry.Open())
        {
            ctx.BeginFigure(points[0], isFilled: true, isClosed: true);
            ctx.PolyLineTo(points.Skip(1).ToList(), isStroked: true, isSmoothJoin: false);
        }
        geometry.Freeze();
        return geometry;
    }
}
