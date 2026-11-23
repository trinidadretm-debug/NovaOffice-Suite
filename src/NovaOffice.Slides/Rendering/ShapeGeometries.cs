using System.Windows;
using System.Windows.Media;
using NovaOffice.Slides.Engine;

namespace NovaOffice.Slides.Rendering;

/// <summary>Contornos de las formas predefinidas dentro de un rectángulo de ancho <c>w</c> y alto <c>h</c>.</summary>
public static class ShapeGeometries
{
    public static Geometry Build(ShapeGeometry kind, double w, double h)
    {
        w = Math.Max(w, 0.5);
        h = Math.Max(h, 0.5);
        var ss = Math.Min(w, h);
        Geometry geometry = kind switch
        {
            ShapeGeometry.Rectangle => new RectangleGeometry(new Rect(0, 0, w, h)),
            ShapeGeometry.RoundRectangle => new RectangleGeometry(new Rect(0, 0, w, h), ss * 0.1667, ss * 0.1667),
            ShapeGeometry.Ellipse => new EllipseGeometry(new Rect(0, 0, w, h)),
            ShapeGeometry.Triangle => Poly((w / 2, 0), (w, h), (0, h)),
            ShapeGeometry.RightTriangle => Poly((0, 0), (w, h), (0, h)),
            ShapeGeometry.Diamond => Poly((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)),
            ShapeGeometry.Parallelogram => Poly((ss * 0.25, 0), (w, 0), (w - ss * 0.25, h), (0, h)),
            ShapeGeometry.Trapezoid => Poly((ss * 0.25, 0), (w - ss * 0.25, 0), (w, h), (0, h)),
            ShapeGeometry.Pentagon => Poly((w / 2, 0), (w, h * 0.382), (w * 0.809, h), (w * 0.191, h), (0, h * 0.382)),
            ShapeGeometry.Hexagon => Poly((ss * 0.25, 0), (w - ss * 0.25, 0), (w, h / 2), (w - ss * 0.25, h), (ss * 0.25, h), (0, h / 2)),
            ShapeGeometry.Octagon => Octagon(w, h, ss * 0.2929),
            ShapeGeometry.Chevron => Poly((0, 0), (w - ss * 0.5, 0), (w, h / 2), (w - ss * 0.5, h), (0, h), (ss * 0.5, h / 2)),
            ShapeGeometry.RightArrow => Arrow(w, h),
            ShapeGeometry.LeftArrow => Transformed(Arrow(w, h), new ScaleTransform(-1, 1, w / 2, h / 2)),
            ShapeGeometry.UpArrow => Transformed(Arrow(h, w), new TransformGroup { Children = { new RotateTransform(-90), new TranslateTransform(0, h) } }),
            ShapeGeometry.DownArrow => Transformed(Arrow(h, w), new TransformGroup { Children = { new RotateTransform(90), new TranslateTransform(w, 0) } }),
            ShapeGeometry.Star5 => Star(w, h, 5, 0.382),
            ShapeGeometry.Heart => Heart(w, h),
            ShapeGeometry.Plus => Plus(w, h, ss * 0.25),
            ShapeGeometry.Callout => Callout(w, h, ss),
            ShapeGeometry.Line or ShapeGeometry.Arrow => Line(w, h),
            _ => new RectangleGeometry(new Rect(0, 0, w, h)),
        };
        geometry.Freeze();
        return geometry;
    }

    private static PathGeometry Poly(params (double X, double Y)[] points)
    {
        var figure = new PathFigure { StartPoint = new Point(points[0].X, points[0].Y), IsClosed = true, IsFilled = true };
        figure.Segments.Add(new PolyLineSegment(points.Skip(1).Select(p => new Point(p.X, p.Y)), true));
        return new PathGeometry(new[] { figure });
    }

    private static Geometry Transformed(Geometry g, Transform t)
    {
        var copy = g.Clone();
        copy.Transform = t;
        return PathGeometry.CreateFromGeometry(copy);
    }

    private static PathGeometry Octagon(double w, double h, double c) =>
        Poly((c, 0), (w - c, 0), (w, c), (w, h - c), (w - c, h), (c, h), (0, h - c), (0, c));

    private static PathGeometry Arrow(double w, double h)
    {
        var head = Math.Min(w, h * 0.5 + h * 0.5) * 0.5;
        head = Math.Min(head, w);
        return Poly((0, h * 0.25), (w - head, h * 0.25), (w - head, 0), (w, h / 2), (w - head, h), (w - head, h * 0.75), (0, h * 0.75));
    }

    private static PathGeometry Star(double w, double h, int points, double inner)
    {
        var list = new List<(double, double)>();
        for (var i = 0; i < points * 2; i++)
        {
            var angle = -Math.PI / 2 + i * Math.PI / points;
            var r = i % 2 == 0 ? 1 : inner;
            list.Add((w / 2 + Math.Cos(angle) * w / 2 * r, h / 2 + Math.Sin(angle) * h / 2 * r * 1.05 + h * 0.025));
        }
        return Poly(list.ToArray());
    }

    private static PathGeometry Heart(double w, double h)
    {
        var figure = new PathFigure { StartPoint = new Point(w * 0.5, h * 0.28), IsClosed = true, IsFilled = true };
        figure.Segments.Add(new BezierSegment(new Point(w * 0.5, h * -0.02), new Point(0, h * -0.02), new Point(0, h * 0.3), true));
        figure.Segments.Add(new BezierSegment(new Point(0, h * 0.62), new Point(w * 0.42, h * 0.78), new Point(w * 0.5, h), true));
        figure.Segments.Add(new BezierSegment(new Point(w * 0.58, h * 0.78), new Point(w, h * 0.62), new Point(w, h * 0.3), true));
        figure.Segments.Add(new BezierSegment(new Point(w, h * -0.02), new Point(w * 0.5, h * -0.02), new Point(w * 0.5, h * 0.28), true));
        return new PathGeometry(new[] { figure });
    }

    private static PathGeometry Plus(double w, double h, double t) =>
        Poly((t, 0), (w - t, 0), (w - t, t), (w, t), (w, h - t), (w - t, h - t), (w - t, h), (t, h), (t, h - t), (0, h - t), (0, t), (t, t));

    private static Geometry Callout(double w, double h, double ss)
    {
        var body = new RectangleGeometry(new Rect(0, 0, w, h), ss * 0.1667, ss * 0.1667);
        var tail = Poly((w * 0.17, h * 0.95), (w * 0.29, h * 1.125), (w * 0.35, h * 0.95));
        return new CombinedGeometry(GeometryCombineMode.Union, body, tail).GetFlattenedPathGeometry();
    }

    private static PathGeometry Line(double w, double h)
    {
        var figure = new PathFigure { StartPoint = new Point(0, 0), IsClosed = false, IsFilled = false };
        figure.Segments.Add(new LineSegment(new Point(w, h), true));
        return new PathGeometry(new[] { figure });
    }

    /// <summary>Punta de flecha (triángulo) al final de una línea de (0,0) a (w,h).</summary>
    public static Geometry ArrowHead(double w, double h, double lineWidth)
    {
        var angle = Math.Atan2(h, w);
        var size = Math.Max(6, lineWidth * 3.5);
        var tip = new Point(w, h);
        var left = new Point(w - size * Math.Cos(angle - 0.45), h - size * Math.Sin(angle - 0.45));
        var right = new Point(w - size * Math.Cos(angle + 0.45), h - size * Math.Sin(angle + 0.45));
        var g = Poly((tip.X, tip.Y), (left.X, left.Y), (right.X, right.Y));
        g.Freeze();
        return g;
    }
}
