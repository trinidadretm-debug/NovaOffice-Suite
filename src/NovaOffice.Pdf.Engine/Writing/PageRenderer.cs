using System.Runtime.CompilerServices;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>Recursos compartidos entre páginas: fuentes, imágenes, estados gráficos.</summary>
internal sealed class SharedResources
{
    public SharedResources(PdfFileWriter file, PdfBuildOptions options)
    {
        File = file;
        Options = options;
        Fonts = new FontEmbedder(file);
    }

    public PdfFileWriter File { get; }
    public PdfBuildOptions Options { get; }
    public FontEmbedder Fonts { get; }
    public Dictionary<(object Image, int Width), int> Images { get; } = new(new ImageKeyComparer());
    public Dictionary<(int Fill, int Stroke), int> Alpha { get; } = new();
    public int NextName { get; set; } = 1;

    public string Name(string prefix) => prefix + NextName++;

    /// <summary>Resolución de destino para imágenes y rasterizados según la calidad pedida.</summary>
    public double TargetDpi => Options.Quality switch
    {
        PdfQuality.High => 300,
        PdfQuality.Minimum => 110,
        _ => 200,
    };

    public int JpegQuality => Options.Quality switch
    {
        PdfQuality.High => 95,
        PdfQuality.Minimum => 55,
        _ => 82,
    };

    private sealed class ImageKeyComparer : IEqualityComparer<(object Image, int Width)>
    {
        public bool Equals((object Image, int Width) x, (object Image, int Width) y) => ReferenceEquals(x.Image, y.Image) && x.Width == y.Width;
        public int GetHashCode((object Image, int Width) obj) => RuntimeHelpers.GetHashCode(obj.Image) ^ obj.Width;
    }
}

/// <summary>Texto colocado en una página (para buscar títulos, vínculos y anclas de comentarios).</summary>
internal sealed class PageTextIndex
{
    public StringBuilder Text { get; } = new();
    public List<Rect> Boxes { get; } = new();

    public void Add(char c, Rect box)
    {
        Text.Append(c);
        Boxes.Add(box);
    }
}

/// <summary>
/// Recorre el árbol visual de WPF y lo traduce a operadores PDF. Todo lo vectorial queda
/// vectorial (texto con fuentes incrustadas, geometrías, degradados); lo que el PDF no
/// puede expresar (efectos, pinceles de imagen o con transparencia en los degradados) se
/// rasteriza a la resolución de la calidad elegida, sólo en esa zona.
/// </summary>
internal sealed class PageRenderer
{
    private readonly SharedResources _shared;
    private readonly PageTextIndex _text;
    private ContentStream _cs;
    private Matrix _toDip = Matrix.Identity;
    private Matrix _dipToStream;
    private readonly Stack<Matrix> _stack = new();

    public PageRenderer(SharedResources shared, ContentStream stream, Matrix dipToStream, PageTextIndex text)
    {
        _shared = shared;
        _cs = stream;
        _dipToStream = dipToStream;
        _text = text;
    }

    private PdfFileWriter File => _shared.File;
    private Matrix LocalToStream => _toDip * _dipToStream;

    private void Push(Matrix m)
    {
        _cs.Op("q");
        _stack.Push(_toDip);
        if (!m.IsIdentity)
        {
            _cs.Cm(m);
            _toDip = m * _toDip;
        }
    }

    private void Pop()
    {
        _cs.Op("Q");
        _toDip = _stack.Pop();
    }

    // ───────────────────────────── Árbol visual ─────────────────────────────

    public void RenderRoot(Visual root)
    {
        RenderContent(root);
    }

    private void RenderVisual(Visual visual)
    {
        if (visual is UIElement { Visibility: not Visibility.Visible }) return;
        var opacity = VisualTreeHelper.GetOpacity(visual);
        if (opacity <= 0.001) return;

        var m = Matrix.Identity;
        if (VisualTreeHelper.GetTransform(visual) is { } transform) m = transform.Value;
        var offset = VisualTreeHelper.GetOffset(visual);
        m.Translate(offset.X, offset.Y);
        if (VisualTreeHelper.GetEffect(visual) is not null || VisualTreeHelper.GetOpacityMask(visual) is not null)
        {
            RasterizeVisual(visual, m);
            return;
        }
        Push(m);
        try
        {
            if (VisualTreeHelper.GetClip(visual) is { } clip) Clip(clip);
            if (opacity < 0.999) Group(opacity, () => RenderContent(visual));
            else RenderContent(visual);
        }
        finally
        {
            Pop();
        }
    }

    private void RenderContent(Visual visual)
    {
        if (VisualTreeHelper.GetDrawing(visual) is { } drawing) RenderDrawing(drawing);
        var count = VisualTreeHelper.GetChildrenCount(visual);
        for (var i = 0; i < count; i++)
            if (VisualTreeHelper.GetChild(visual, i) is Visual child) RenderVisual(child);
    }

    /// <summary>Grupo de transparencia: el contenido se dibuja en un Form XObject y se compone con la opacidad indicada.</summary>
    private void Group(double opacity, Action content)
    {
        var parent = _cs;
        var parentDipToStream = _dipToStream;
        var form = new ContentStream();
        _cs = form;
        Matrix inverse = _toDip;
        if (inverse.HasInverse) inverse.Invert();
        _dipToStream = inverse;
        var depth = _stack.Count;
        try
        {
            content();
        }
        finally
        {
            while (_stack.Count > depth) Pop();
            _cs = parent;
            _dipToStream = parentDipToStream;
        }
        var formObj = File.AddStream($" /Type /XObject /Subtype /Form /BBox [-30000 -30000 30000 30000] /Group <</S /Transparency>> /Resources {form.Resources()}", form.Bytes());
        var name = _shared.Name("Fm");
        _cs.XObjects[name] = formObj;
        _cs.UsesTransparency = true;
        _cs.Op("q");
        SetAlpha(opacity, opacity);
        _cs.Op($"/{name} Do");
        _cs.Op("Q");
    }

    private void SetAlpha(double fill, double stroke)
    {
        var key = ((int)Math.Round(fill * 1000), (int)Math.Round(stroke * 1000));
        if (key is (1000, 1000)) return;
        if (!_shared.Alpha.TryGetValue(key, out var obj))
        {
            obj = File.Add($"<</Type /ExtGState /ca {PdfSyntax.Num(key.Item1 / 1000.0)} /CA {PdfSyntax.Num(key.Item2 / 1000.0)}>>");
            _shared.Alpha[key] = obj;
        }
        var name = "GA" + key.Item1 + "_" + key.Item2;
        _cs.ExtGStates[name] = obj;
        _cs.UsesTransparency = true;
        _cs.Op($"/{name} gs");
    }

    // ───────────────────────────── Dibujos ─────────────────────────────

    private void RenderDrawing(Drawing drawing)
    {
        switch (drawing)
        {
            case DrawingGroup group:
                RenderGroup(group);
                break;
            case GeometryDrawing g:
                RenderGeometry(g.Geometry, g.Brush, g.Pen);
                break;
            case GlyphRunDrawing text:
                RenderGlyphRun(text.GlyphRun, text.ForegroundBrush);
                break;
            case ImageDrawing image:
                RenderImage(image.ImageSource, image.Rect);
                break;
        }
    }

    private void RenderGroup(DrawingGroup group)
    {
        if (group.Children.Count == 0 || group.Opacity <= 0.001) return;
        Push(group.Transform?.Value ?? Matrix.Identity);
        try
        {
            if (group.ClipGeometry is { } clip) Clip(clip);
            if (group.OpacityMask is not null || group.BitmapEffect is not null)
            {
                Rasterize(dc => dc.DrawDrawing(group), group.Bounds);
                return;
            }
            void Children()
            {
                foreach (var child in group.Children) RenderDrawing(child);
            }
            if (group.Opacity < 0.999) Group(group.Opacity, Children);
            else Children();
        }
        finally
        {
            Pop();
        }
    }

    private void Clip(Geometry clip)
    {
        var path = PathData(clip, out var evenOdd);
        if (path.Length == 0)
        {
            _cs.Op("0 0 m h W n"); // recorte vacío: nada visible
            return;
        }
        _cs.Ops.Append(path);
        _cs.Op(evenOdd ? "W* n" : "W n");
    }

    // ───────────────────────────── Geometrías ─────────────────────────────

    private void RenderGeometry(Geometry? geometry, Brush? brush, Pen? pen)
    {
        if (geometry is null || geometry.IsEmpty()) return;
        var bounds = geometry.Bounds;
        if (brush is GradientBrush gradient && IsVectorGradient(gradient) && GradientFill(geometry, gradient, bounds))
        {
            // Relleno resuelto como Form XObject.
        }
        else if (brush is not null && brush.Opacity > 0.001)
        {
            if (TryBeginFill(brush, bounds, out var fallback))
            {
                var path = PathData(geometry, out var evenOdd);
                if (path.Length > 0)
                {
                    _cs.Ops.Append(path);
                    _cs.Op(evenOdd ? "f*" : "f");
                }
                _cs.Op("Q");
            }
            else if (fallback) Rasterize(dc => dc.DrawGeometry(brush, null, geometry), bounds);
        }
        if (pen is { Brush: not null } && pen.Thickness > 0 && pen.Brush.Opacity > 0.001)
        {
            if (pen.Brush is SolidColorBrush || IsVectorGradient(pen.Brush))
            {
                if (TryBeginStroke(pen, bounds))
                {
                    var path = PathData(geometry, out _, strokeOnly: true);
                    if (path.Length > 0)
                    {
                        _cs.Ops.Append(path);
                        _cs.Op("S");
                    }
                    _cs.Op("Q");
                }
            }
            else
            {
                var widened = geometry.GetWidenedPathGeometry(pen);
                Rasterize(dc => dc.DrawGeometry(pen.Brush, null, widened), widened.Bounds);
            }
        }
    }

    /// <summary>Abre "q" y fija el color/patrón de relleno. false = no se puede vectorizar (<paramref name="fallback"/> indica rasterizar).</summary>
    private bool TryBeginFill(Brush brush, Rect bounds, out bool fallback)
    {
        fallback = false;
        switch (brush)
        {
            case SolidColorBrush solid:
                var alpha = solid.Color.A / 255.0 * solid.Opacity;
                if (alpha <= 0.001) return false;
                _cs.Op("q");
                SetAlpha(alpha, 1);
                _cs.Rgb(solid.Color, stroke: false);
                return true;
            case GradientBrush gradient when IsVectorGradient(gradient):
                var pattern = GradientPattern(gradient, bounds);
                if (pattern is null) { fallback = true; return false; }
                _cs.Op("q");
                _cs.Op($"/Pattern cs /{pattern} scn");
                return true;
            default:
                fallback = true;
                return false;
        }
    }

    private bool TryBeginStroke(Pen pen, Rect bounds)
    {
        _cs.Op("q");
        if (pen.Brush is SolidColorBrush solid)
        {
            var alpha = solid.Color.A / 255.0 * solid.Opacity;
            if (alpha <= 0.001)
            {
                _cs.Op("Q");
                return false;
            }
            SetAlpha(1, alpha);
            _cs.Rgb(solid.Color, stroke: true);
        }
        else
        {
            var pattern = GradientPattern((GradientBrush)pen.Brush, bounds);
            if (pattern is null)
            {
                _cs.Op("Q");
                return false;
            }
            _cs.Op($"/Pattern CS /{pattern} SCN");
        }
        _cs.Op($"{PdfSyntax.Num(pen.Thickness)} w");
        _cs.Op((pen.StartLineCap switch { PenLineCap.Round or PenLineCap.Triangle => 1, PenLineCap.Square => 2, _ => 0 }) + " J");
        _cs.Op((pen.LineJoin switch { PenLineJoin.Round => 1, PenLineJoin.Bevel => 2, _ => 0 }) + " j");
        _cs.Op($"{PdfSyntax.Num(Math.Max(1, pen.MiterLimit / 2))} M");
        if (pen.DashStyle is { Dashes.Count: > 0 } dash && dash.Dashes.Any(d => d > 0))
        {
            var values = dash.Dashes.Select(d => PdfSyntax.Num(Math.Max(0, d) * pen.Thickness));
            _cs.Op($"[{string.Join(' ', values)}] {PdfSyntax.Num(dash.Offset * pen.Thickness)} d");
            if (pen.DashCap == PenLineCap.Round) _cs.Op("1 J");
        }
        return true;
    }

    private static bool IsVectorGradient(Brush brush) =>
        brush is GradientBrush g && g.GradientStops.Count > 0 && g.Opacity >= 0.999
        && g.GradientStops.All(s => s.Color.A == 255) && g.SpreadMethod == GradientSpreadMethod.Pad
        && (brush is LinearGradientBrush || brush is RadialGradientBrush);

    /// <summary>Sombreado del degradado y la matriz que lo lleva al espacio local.</summary>
    private (int Shading, Matrix ToLocal)? Shading(GradientBrush brush, Rect bounds)
    {
        var stops = brush.GradientStops.OrderBy(s => s.Offset).Select(s => (Offset: Math.Clamp(s.Offset, 0, 1), s.Color)).ToList();
        if (stops.Count == 0) return null;
        if (stops[0].Offset > 0) stops.Insert(0, (0, stops[0].Color));
        if (stops[^1].Offset < 1) stops.Add((1, stops[^1].Color));
        if (stops.Count == 1) stops.Add((1, stops[0].Color));
        var function = Function(stops);

        Matrix unitToLocal = Matrix.Identity;
        if (brush.MappingMode == BrushMappingMode.RelativeToBoundingBox)
        {
            if (bounds.IsEmpty || bounds.Width <= 0 && bounds.Height <= 0) return null;
            if (brush.RelativeTransform is { } rel) unitToLocal = rel.Value;
            unitToLocal.Scale(Math.Max(bounds.Width, 0.001), Math.Max(bounds.Height, 0.001));
            unitToLocal.Translate(bounds.X, bounds.Y);
        }
        var toLocal = unitToLocal * (brush.Transform?.Value ?? Matrix.Identity);

        string shading;
        if (brush is LinearGradientBrush linear)
        {
            shading = $"<</ShadingType 2 /ColorSpace /DeviceRGB /Coords [{PdfSyntax.Num(linear.StartPoint.X)} {PdfSyntax.Num(linear.StartPoint.Y)} {PdfSyntax.Num(linear.EndPoint.X)} {PdfSyntax.Num(linear.EndPoint.Y)}] /Function {function} /Extend [true true]>>";
        }
        else
        {
            var radial = (RadialGradientBrush)brush;
            var rx = Math.Max(radial.RadiusX, 1e-6);
            var ry = Math.Max(radial.RadiusY, 1e-6);
            var k = rx / ry;
            toLocal = new Matrix(1, 0, 0, 1 / k, 0, 0) * toLocal;
            shading = $"<</ShadingType 3 /ColorSpace /DeviceRGB /Coords [{PdfSyntax.Num(radial.GradientOrigin.X)} {PdfSyntax.Num(radial.GradientOrigin.Y * k)} 0 {PdfSyntax.Num(radial.Center.X)} {PdfSyntax.Num(radial.Center.Y * k)} {PdfSyntax.Num(rx)}] /Function {function} /Extend [true true]>>";
        }
        return (File.Add(shading), toLocal);
    }

    private string? GradientPattern(GradientBrush brush, Rect bounds)
    {
        if (Shading(brush, bounds) is not { } sh) return null;
        var m = sh.ToLocal * LocalToStream;
        var patternObj = File.Add($"<</Type /Pattern /PatternType 2 /Shading {PdfSyntax.Ref(sh.Shading)} /Matrix [{PdfSyntax.Num(m.M11)} {PdfSyntax.Num(m.M12)} {PdfSyntax.Num(m.M21)} {PdfSyntax.Num(m.M22)} {PdfSyntax.Num(m.OffsetX)} {PdfSyntax.Num(m.OffsetY)}]>>");
        var name = _shared.Name("P");
        _cs.Patterns[name] = patternObj;
        return name;
    }

    /// <summary>
    /// Relleno con degradado dentro de un Form XObject propio (recorte + operador sh). Así, si después se
    /// edita la página con PDFium, el degradado se conserva: PDFium copia los Form XObject tal cual,
    /// pero no sabe reescribir rellenos con patrón.
    /// </summary>
    private bool GradientFill(Geometry geometry, GradientBrush brush, Rect bounds)
    {
        if (Shading(brush, bounds) is not { } sh) return false;
        var path = PathData(geometry, out var evenOdd);
        if (path.Length == 0) return true;
        var m = sh.ToLocal;
        var content = path + (evenOdd ? "W* n\n" : "W n\n")
                      + $"{PdfSyntax.Num(m.M11)} {PdfSyntax.Num(m.M12)} {PdfSyntax.Num(m.M21)} {PdfSyntax.Num(m.M22)} {PdfSyntax.Num(m.OffsetX)} {PdfSyntax.Num(m.OffsetY)} cm\n/Sh0 sh\n";
        var form = File.AddStream($" /Type /XObject /Subtype /Form /BBox [-30000 -30000 30000 30000] /Resources <</Shading <</Sh0 {PdfSyntax.Ref(sh.Shading)}>>>>",
            System.Text.Encoding.Latin1.GetBytes(content));
        var name = _shared.Name("Fg");
        _cs.XObjects[name] = form;
        _cs.Op($"/{name} Do");
        return true;
    }

    private static string Function(List<(double Offset, Color Color)> stops)
    {
        static string C(Color c) => $"[{PdfSyntax.Num(c.R / 255.0)} {PdfSyntax.Num(c.G / 255.0)} {PdfSyntax.Num(c.B / 255.0)}]";
        static string Pair(Color a, Color b) => $"<</FunctionType 2 /Domain [0 1] /C0 {C(a)} /C1 {C(b)} /N 1>>";
        if (stops.Count == 2) return Pair(stops[0].Color, stops[1].Color);
        var functions = new StringBuilder();
        var bounds = new StringBuilder();
        var encode = new StringBuilder();
        var last = 0.0;
        for (var i = 0; i < stops.Count - 1; i++)
        {
            functions.Append(Pair(stops[i].Color, stops[i + 1].Color)).Append(' ');
            encode.Append("0 1 ");
            if (i > 0)
            {
                var b = Math.Max(stops[i].Offset, last + 1e-4);
                bounds.Append(PdfSyntax.Num(Math.Min(b, 1 - 1e-4))).Append(' ');
                last = b;
            }
        }
        return $"<</FunctionType 3 /Domain [0 1] /Functions [{functions}] /Bounds [{bounds}] /Encode [{encode}]>>";
    }

    /// <summary>Convierte una geometría WPF en operadores de trazado (m, l, c, h).</summary>
    private static string PathData(Geometry geometry, out bool evenOdd, bool strokeOnly = false)
    {
        // Atajos para lo más frecuente (celdas, bordes, recortes): mucho más rápidos que convertir a PathGeometry.
        var simpleTransform = geometry.Transform?.Value ?? Matrix.Identity;
        if (geometry is RectangleGeometry { RadiusX: 0, RadiusY: 0 } rg && !rg.Rect.IsEmpty)
        {
            evenOdd = false;
            var r = rg.Rect;
            if (simpleTransform.IsIdentity)
                return $"{PdfSyntax.Num(r.X)} {PdfSyntax.Num(r.Y)} {PdfSyntax.Num(r.Width)} {PdfSyntax.Num(r.Height)} re\n";
            var a = simpleTransform.Transform(r.TopLeft);
            var b = simpleTransform.Transform(r.TopRight);
            var c = simpleTransform.Transform(r.BottomRight);
            var d = simpleTransform.Transform(r.BottomLeft);
            return $"{PdfSyntax.Num(a.X)} {PdfSyntax.Num(a.Y)} m {PdfSyntax.Num(b.X)} {PdfSyntax.Num(b.Y)} l {PdfSyntax.Num(c.X)} {PdfSyntax.Num(c.Y)} l {PdfSyntax.Num(d.X)} {PdfSyntax.Num(d.Y)} l h\n";
        }
        if (geometry is LineGeometry lineGeometry)
        {
            evenOdd = false;
            var a = simpleTransform.Transform(lineGeometry.StartPoint);
            var b = simpleTransform.Transform(lineGeometry.EndPoint);
            return $"{PdfSyntax.Num(a.X)} {PdfSyntax.Num(a.Y)} m {PdfSyntax.Num(b.X)} {PdfSyntax.Num(b.Y)} l\n";
        }
        var path = geometry as PathGeometry ?? PathGeometry.CreateFromGeometry(geometry);
        evenOdd = path.FillRule == FillRule.EvenOdd;
        var transform = path.Transform?.Value ?? Matrix.Identity;
        var sb = new StringBuilder();
        void Pt(Point p)
        {
            p = transform.Transform(p);
            sb.Append(PdfSyntax.Num(p.X)).Append(' ').Append(PdfSyntax.Num(p.Y));
        }
        foreach (var figure in path.Figures)
        {
            if (!strokeOnly && !figure.IsFilled) continue;
            var current = figure.StartPoint;
            Pt(current);
            sb.Append(" m\n");
            foreach (var segment in figure.Segments)
            {
                switch (segment)
                {
                    case LineSegment line:
                        Pt(line.Point); sb.Append(" l\n");
                        current = line.Point;
                        break;
                    case PolyLineSegment poly:
                        foreach (var p in poly.Points) { Pt(p); sb.Append(" l\n"); current = p; }
                        break;
                    case BezierSegment bez:
                        Pt(bez.Point1); sb.Append(' '); Pt(bez.Point2); sb.Append(' '); Pt(bez.Point3); sb.Append(" c\n");
                        current = bez.Point3;
                        break;
                    case PolyBezierSegment pb:
                        for (var i = 0; i + 2 < pb.Points.Count; i += 3)
                        {
                            Pt(pb.Points[i]); sb.Append(' '); Pt(pb.Points[i + 1]); sb.Append(' '); Pt(pb.Points[i + 2]); sb.Append(" c\n");
                            current = pb.Points[i + 2];
                        }
                        break;
                    case QuadraticBezierSegment q:
                        Quad(current, q.Point1, q.Point2);
                        current = q.Point2;
                        break;
                    case PolyQuadraticBezierSegment pq:
                        for (var i = 0; i + 1 < pq.Points.Count; i += 2)
                        {
                            Quad(current, pq.Points[i], pq.Points[i + 1]);
                            current = pq.Points[i + 1];
                        }
                        break;
                    case ArcSegment arc:
                        foreach (var (c1, c2, end) in ArcToBeziers(current, arc))
                        {
                            Pt(c1); sb.Append(' '); Pt(c2); sb.Append(' '); Pt(end); sb.Append(" c\n");
                        }
                        current = arc.Point;
                        break;
                }
            }
            if (figure.IsClosed) sb.Append("h\n");
        }
        return sb.ToString();

        void Quad(Point p0, Point p1, Point p2)
        {
            var c1 = p0 + (p1 - p0) * (2.0 / 3);
            var c2 = p2 + (p1 - p2) * (2.0 / 3);
            Pt(c1); sb.Append(' '); Pt(c2); sb.Append(' '); Pt(p2); sb.Append(" c\n");
        }
    }

    /// <summary>Arco elíptico (parametrización de SVG) → curvas de Bézier cúbicas.</summary>
    internal static List<(Point, Point, Point)> ArcToBeziers(Point start, ArcSegment arc)
    {
        var result = new List<(Point, Point, Point)>();
        var end = arc.Point;
        var rx = Math.Abs(arc.Size.Width);
        var ry = Math.Abs(arc.Size.Height);
        if (rx < 1e-9 || ry < 1e-9 || (start - end).Length < 1e-9)
        {
            result.Add((start, end, end));
            return result;
        }
        var phi = arc.RotationAngle * Math.PI / 180;
        var cos = Math.Cos(phi);
        var sin = Math.Sin(phi);
        var dx = (start.X - end.X) / 2;
        var dy = (start.Y - end.Y) / 2;
        var x1 = cos * dx + sin * dy;
        var y1 = -sin * dx + cos * dy;
        var lambda = x1 * x1 / (rx * rx) + y1 * y1 / (ry * ry);
        if (lambda > 1)
        {
            rx *= Math.Sqrt(lambda);
            ry *= Math.Sqrt(lambda);
        }
        var sweep = arc.SweepDirection == SweepDirection.Clockwise;
        var num = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1;
        var den = rx * rx * y1 * y1 + ry * ry * x1 * x1;
        var coef = Math.Sqrt(Math.Max(0, num / den)) * (arc.IsLargeArc == sweep ? -1 : 1);
        var cx1 = coef * rx * y1 / ry;
        var cy1 = -coef * ry * x1 / rx;
        var cx = cos * cx1 - sin * cy1 + (start.X + end.X) / 2;
        var cy = sin * cx1 + cos * cy1 + (start.Y + end.Y) / 2;
        static double Angle(double ux, double uy, double vx, double vy)
        {
            var a = Math.Atan2(ux * vy - uy * vx, ux * vx + uy * vy);
            return a;
        }
        var theta1 = Angle(1, 0, (x1 - cx1) / rx, (y1 - cy1) / ry);
        var delta = Angle((x1 - cx1) / rx, (y1 - cy1) / ry, (-x1 - cx1) / rx, (-y1 - cy1) / ry);
        if (!sweep && delta > 0) delta -= 2 * Math.PI;
        else if (sweep && delta < 0) delta += 2 * Math.PI;
        var segments = (int)Math.Ceiling(Math.Abs(delta) / (Math.PI / 2) - 1e-9);
        segments = Math.Max(1, segments);
        var step = delta / segments;
        var t = 4.0 / 3 * Math.Tan(step / 4);
        Point Map(double x, double y) => new(cx + rx * x * cos - ry * y * sin, cy + rx * x * sin + ry * y * cos);
        var angle = theta1;
        for (var i = 0; i < segments; i++)
        {
            var a1 = angle;
            var a2 = angle + step;
            var c1 = Map(Math.Cos(a1) - t * Math.Sin(a1), Math.Sin(a1) + t * Math.Cos(a1));
            var c2 = Map(Math.Cos(a2) + t * Math.Sin(a2), Math.Sin(a2) - t * Math.Cos(a2));
            var p = i == segments - 1 ? end : Map(Math.Cos(a2), Math.Sin(a2));
            result.Add((c1, c2, p));
            angle = a2;
        }
        return result;
    }

    // ───────────────────────────── Texto ─────────────────────────────

    private void RenderGlyphRun(GlyphRun run, Brush? brush)
    {
        if (brush is null || run.GlyphIndices.Count == 0) return;
        var face = run.GlyphTypeface;
        var font = _shared.Fonts.Get(face);
        var size = run.FontRenderingEmSize;
        IndexText(run);
        if (font is null || !(brush is SolidColorBrush || IsVectorGradient(brush)))
        {
            var outline = run.BuildGeometry();
            RenderGeometry(outline, brush, null);
            return;
        }

        var ink = new Rect(run.BaselineOrigin.X, run.BaselineOrigin.Y - size, Math.Max(size, run.AdvanceWidths.Sum()), size);
        if (brush is GradientBrush)
        {
            // La caja exacta sólo hace falta para colocar un degradado relativo.
            var exact = run.ComputeInkBoundingBox();
            if (!exact.IsEmpty)
            {
                exact.Offset(run.BaselineOrigin.X, run.BaselineOrigin.Y);
                ink = exact;
            }
        }
        if (!TryBeginFill(brush, ink, out _)) return;
        _cs.Fonts[font.Resource] = font.Object;
        MapUnicode(run, font);

        var bold = (run.GlyphTypeface.StyleSimulations & StyleSimulations.BoldSimulation) != 0;
        var italic = (run.GlyphTypeface.StyleSimulations & StyleSimulations.ItalicSimulation) != 0;
        var skew = italic ? 0.21 : 0;
        if (bold && brush is SolidColorBrush sb)
        {
            _cs.Rgb(sb.Color, stroke: true);
            _cs.Op($"2 Tr {PdfSyntax.Num(size * 0.03)} w");
        }
        _cs.Op("BT");
        _cs.Op($"/{font.Resource} {PdfSyntax.Num(size)} Tf");
        var glyphs = run.GlyphIndices;
        var advances = run.AdvanceWidths;
        var offsets = run.GlyphOffsets;
        var rtl = run.BidiLevel % 2 == 1;
        var simple = !rtl && (offsets is null || offsets.All(o => Math.Abs(o.X) < 1e-6 && Math.Abs(o.Y) < 1e-6));
        var skipNotdef = _shared.Options.PdfA;
        if (simple)
        {
            _cs.Op($"1 0 {PdfSyntax.Num(skew)} -1 {PdfSyntax.Num(run.BaselineOrigin.X)} {PdfSyntax.Num(run.BaselineOrigin.Y)} Tm");
            var tj = new StringBuilder("[<");
            var open = true;
            for (var i = 0; i < glyphs.Count; i++)
            {
                var g = glyphs[i];
                var natural = font.Width(g) * 1000;
                double adjust;
                if (g == 0 && skipNotdef)
                {
                    adjust = -advances[i] * 1000 / size;
                }
                else
                {
                    if (!open) { tj.Append('<'); open = true; }
                    tj.Append(g.ToString("X4"));
                    font.Used.Add(g);
                    adjust = Math.Round(natural) - advances[i] * 1000 / size;
                }
                if (Math.Abs(adjust) > 0.05 && i < glyphs.Count - 1)
                {
                    if (open) { tj.Append('>'); open = false; }
                    tj.Append(' ').Append(PdfSyntax.Num(adjust)).Append(' ');
                }
            }
            if (open) tj.Append('>');
            tj.Append("] TJ");
            _cs.Op(tj.ToString().Replace("[<>", "[").Replace("<>", ""));
        }
        else
        {
            var cumulative = 0.0;
            for (var i = 0; i < glyphs.Count; i++)
            {
                var g = glyphs[i];
                var adv = advances[i];
                var off = offsets is null || i >= offsets.Count ? new Point() : offsets[i];
                var x = rtl ? run.BaselineOrigin.X - cumulative - adv - off.X : run.BaselineOrigin.X + cumulative + off.X;
                var y = run.BaselineOrigin.Y - off.Y;
                cumulative += adv;
                if (g == 0 && skipNotdef) continue;
                font.Used.Add(g);
                _cs.Op($"1 0 {PdfSyntax.Num(skew)} -1 {PdfSyntax.Num(x)} {PdfSyntax.Num(y)} Tm <{g:X4}> Tj");
            }
        }
        _cs.Op("ET");
        _cs.Op("Q");
    }

    private static void MapUnicode(GlyphRun run, FontEmbedder.EmbeddedFont font)
    {
        var chars = run.Characters;
        var glyphs = run.GlyphIndices;
        if (chars is null || chars.Count == 0) return;
        var map = run.ClusterMap;
        if (map is null || map.Count != chars.Count)
        {
            for (var i = 0; i < Math.Min(chars.Count, glyphs.Count); i++)
                font.Unicode.TryAdd(glyphs[i], chars[i].ToString());
            return;
        }
        var c = 0;
        while (c < chars.Count)
        {
            var glyphStart = map[c];
            var c2 = c;
            while (c2 < chars.Count && map[c2] == glyphStart) c2++;
            var glyphEnd = c2 < chars.Count ? map[c2] : glyphs.Count;
            var text = new string(chars.Skip(c).Take(c2 - c).ToArray());
            if (glyphStart < glyphs.Count) font.Unicode.TryAdd(glyphs[glyphStart], text);
            for (var g = glyphStart + 1; g < glyphEnd && g < glyphs.Count; g++) font.Unicode.TryAdd(glyphs[g], "");
            c = c2;
        }
    }

    /// <summary>Guarda cada carácter con su caja (en DIP de la página) para localizar textos después.</summary>
    private void IndexText(GlyphRun run)
    {
        var chars = run.Characters;
        if (chars is null || chars.Count == 0) return;
        var face = run.GlyphTypeface;
        var size = run.FontRenderingEmSize;
        var ascent = face.Baseline * size;
        var descent = (face.Height - face.Baseline) * size;
        var advances = run.AdvanceWidths;
        var positions = new double[advances.Count + 1];
        for (var i = 0; i < advances.Count; i++) positions[i + 1] = positions[i] + advances[i];
        var map = run.ClusterMap;
        var origin = run.BaselineOrigin;
        var rtl = run.BidiLevel % 2 == 1;
        var c = 0;
        while (c < chars.Count)
        {
            var g0 = map is null || map.Count != chars.Count ? Math.Min(c, advances.Count - 1) : map[c];
            var c2 = c + 1;
            if (map is not null && map.Count == chars.Count) while (c2 < chars.Count && map[c2] == g0) c2++;
            var g1 = map is not null && map.Count == chars.Count ? (c2 < chars.Count ? map[c2] : advances.Count) : Math.Min(g0 + 1, advances.Count);
            var x0 = positions[Math.Clamp(g0, 0, advances.Count)];
            var x1 = positions[Math.Clamp(g1, 0, advances.Count)];
            var n = c2 - c;
            for (var k = 0; k < n; k++)
            {
                var a = x0 + (x1 - x0) * k / n;
                var b = x0 + (x1 - x0) * (k + 1) / n;
                var left = rtl ? origin.X - b : origin.X + a;
                var right = rtl ? origin.X - a : origin.X + b;
                var local = new Rect(new Point(left, origin.Y - ascent), new Point(right, origin.Y + descent));
                _text.Add(chars[c + k], TransformRect(local, _toDip));
            }
            c = c2;
        }
        _text.Add('\n', Rect.Empty);
    }

    private static Rect TransformRect(Rect r, Matrix m)
    {
        if (r.IsEmpty) return r;
        var p1 = m.Transform(r.TopLeft);
        var p2 = m.Transform(r.TopRight);
        var p3 = m.Transform(r.BottomLeft);
        var p4 = m.Transform(r.BottomRight);
        var result = new Rect(p1, p2);
        result.Union(p3);
        result.Union(p4);
        return result;
    }

    // ───────────────────────────── Imágenes ─────────────────────────────

    private void RenderImage(ImageSource? source, Rect rect)
    {
        if (source is null || rect.IsEmpty || rect.Width <= 0 || rect.Height <= 0) return;
        if (source is DrawingImage drawingImage)
        {
            var bounds = drawingImage.Drawing.Bounds;
            if (bounds.IsEmpty || bounds.Width <= 0 || bounds.Height <= 0) return;
            var m = Matrix.Identity;
            m.Translate(-bounds.X, -bounds.Y);
            m.Scale(rect.Width / bounds.Width, rect.Height / bounds.Height);
            m.Translate(rect.X, rect.Y);
            Push(m);
            try { RenderDrawing(drawingImage.Drawing); }
            finally { Pop(); }
            return;
        }
        if (source is not BitmapSource bitmap) return;
        var obj = ImageObject(bitmap, rect);
        if (obj == 0) return;
        var name = "Im" + obj;
        _cs.XObjects[name] = obj;
        _cs.Op("q");
        _cs.Cm(new Matrix(rect.Width, 0, 0, -rect.Height, rect.X, rect.Y + rect.Height));
        _cs.Op($"/{name} Do");
        _cs.Op("Q");
    }

    /// <summary>Escala del dibujo actual en DIP por unidad local (para calcular resoluciones).</summary>
    private double CurrentScale => Math.Sqrt(Math.Abs(_toDip.Determinant));

    private int ImageObject(BitmapSource bitmap, Rect rect)
    {
        var drawnInches = Math.Max(rect.Width * CurrentScale / 96, 0.01);
        var targetWidth = (int)Math.Ceiling(drawnInches * _shared.TargetDpi);
        var width = bitmap.PixelWidth;
        var height = bitmap.PixelHeight;
        if (width <= 0 || height <= 0) return 0;
        var scale = targetWidth < width && _shared.Options.Quality != PdfQuality.High ? targetWidth / (double)width
            : _shared.Options.Quality == PdfQuality.High && width > targetWidth * 1.5 ? targetWidth * 1.5 / width : 1;
        var key = ((object)bitmap, scale < 1 ? targetWidth : width);
        if (_shared.Images.TryGetValue(key, out var existing)) return existing;

        BitmapSource source = bitmap;
        if (scale < 1)
        {
            source = new TransformedBitmap(bitmap, new ScaleTransform(scale, scale));
        }
        var converted = new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);
        var w = converted.PixelWidth;
        var h = converted.PixelHeight;
        var pixels = new byte[w * h * 4];
        converted.CopyPixels(pixels, w * 4, 0);

        var hasAlpha = false;
        for (var i = 3; i < pixels.Length; i += 4)
            if (pixels[i] != 255) { hasAlpha = true; break; }

        int? smask = null;
        if (hasAlpha)
        {
            var alpha = new byte[w * h];
            for (int i = 0, j = 3; i < alpha.Length; i++, j += 4) alpha[i] = pixels[j];
            smask = File.AddStream($" /Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceGray /BitsPerComponent 8", alpha);
            _cs.UsesTransparency = true;
        }

        var useJpeg = !hasAlpha && IsPhoto(bitmap, pixels);
        int obj;
        var smaskEntry = smask is null ? "" : $" /SMask {PdfSyntax.Ref(smask.Value)}";
        if (useJpeg)
        {
            var encoder = new JpegBitmapEncoder { QualityLevel = _shared.JpegQuality };
            encoder.Frames.Add(BitmapFrame.Create(new FormatConvertedBitmap(converted, PixelFormats.Bgr24, null, 0)));
            using var ms = new MemoryStream();
            encoder.Save(ms);
            obj = File.Reserve();
            File.SetStream(obj, $" /Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceRGB /BitsPerComponent 8", ms.ToArray(), compress: false, filter: "/DCTDecode");
        }
        else
        {
            var rgb = new byte[w * h * 3];
            for (int i = 0, j = 0; i < rgb.Length; i += 3, j += 4)
            {
                var a = pixels[j + 3];
                if (a == 0)
                {
                    // Píxel transparente: blanco (evita halos oscuros en visores sin máscara suave).
                    rgb[i] = rgb[i + 1] = rgb[i + 2] = 255;
                    continue;
                }
                rgb[i] = pixels[j + 2];
                rgb[i + 1] = pixels[j + 1];
                rgb[i + 2] = pixels[j];
            }
            obj = File.AddStream($" /Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceRGB /BitsPerComponent 8{smaskEntry}", rgb);
        }
        _shared.Images[key] = obj;
        return obj;
    }

    /// <summary>Fotografía (muchos colores, origen JPEG): se comprime con pérdida. Gráficos y capturas, sin pérdida.</summary>
    private static bool IsPhoto(BitmapSource original, byte[] bgra)
    {
        if (original is BitmapFrame { Decoder: JpegBitmapDecoder }) return true;
        var pixelCount = bgra.Length / 4;
        if (pixelCount < 64 * 64) return false;
        var colors = new HashSet<int>();
        var step = Math.Max(1, pixelCount / 4096);
        for (var p = 0; p < pixelCount; p += step)
        {
            var i = p * 4;
            colors.Add(bgra[i] | bgra[i + 1] << 8 | bgra[i + 2] << 16);
            if (colors.Count > 600) return true;
        }
        return false;
    }

    // ───────────────────────────── Rasterizado de lo no vectorial ─────────────────────────────

    private void Rasterize(Action<DrawingContext> draw, Rect bounds)
    {
        if (bounds.IsEmpty || bounds.Width <= 0 || bounds.Height <= 0) return;
        var pixelsPerUnit = CurrentScale * _shared.TargetDpi / 96;
        var pw = (int)Math.Ceiling(bounds.Width * pixelsPerUnit);
        var ph = (int)Math.Ceiling(bounds.Height * pixelsPerUnit);
        var limit = 4000.0 / Math.Max(pw, ph);
        if (limit < 1)
        {
            pixelsPerUnit *= limit;
            pw = (int)Math.Ceiling(bounds.Width * pixelsPerUnit);
            ph = (int)Math.Ceiling(bounds.Height * pixelsPerUnit);
        }
        pw = Math.Max(1, pw);
        ph = Math.Max(1, ph);
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.PushTransform(new MatrixTransform(pixelsPerUnit, 0, 0, pixelsPerUnit, -bounds.X * pixelsPerUnit, -bounds.Y * pixelsPerUnit));
            draw(dc);
            dc.Pop();
        }
        var rtb = new RenderTargetBitmap(pw, ph, 96, 96, PixelFormats.Pbgra32);
        rtb.Render(visual);
        rtb.Freeze();
        RenderImage(rtb, new Rect(bounds.X, bounds.Y, pw / pixelsPerUnit, ph / pixelsPerUnit));
    }

    /// <summary>
    /// Efectos (sombras, desenfoques) y máscaras de opacidad: se rasteriza el elemento tal como lo
    /// dibuja WPF. RenderTargetBitmap coloca el visual con su desplazamiento dentro del padre, por eso
    /// se trabaja en coordenadas del padre y luego se recorta la zona ocupada.
    /// </summary>
    private void RasterizeVisual(Visual visual, Matrix toParent)
    {
        var local = VisualTreeHelper.GetDescendantBounds(visual);
        if (VisualTreeHelper.GetContentBounds(visual) is { IsEmpty: false } content) local.Union(content);
        if (local.IsEmpty) return;
        local.Inflate(Math.Max(16, local.Width * 0.06), Math.Max(16, local.Height * 0.06));
        var area = TransformRect(local, toParent);
        area.Intersect(new Rect(0, 0, Math.Max(0, area.Right), Math.Max(0, area.Bottom)));
        if (area.IsEmpty || area.Width < 0.5 || area.Height < 0.5) return;
        var scale = CurrentScale * _shared.TargetDpi / 96;
        var limit = 6000.0 / Math.Max(area.Right * scale, area.Bottom * scale);
        if (limit < 1) scale *= limit;
        var pw = Math.Max(1, (int)Math.Ceiling(area.Right * scale));
        var ph = Math.Max(1, (int)Math.Ceiling(area.Bottom * scale));
        var rtb = new RenderTargetBitmap(pw, ph, 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        rtb.Render(visual);
        var x0 = Math.Clamp((int)Math.Floor(area.Left * scale), 0, pw - 1);
        var y0 = Math.Clamp((int)Math.Floor(area.Top * scale), 0, ph - 1);
        var crop = new CroppedBitmap(rtb, new Int32Rect(x0, y0, pw - x0, ph - y0));
        crop.Freeze();
        RenderImage(crop, new Rect(x0 / scale, y0 / scale, (pw - x0) / scale, (ph - y0) / scale));
    }
}
