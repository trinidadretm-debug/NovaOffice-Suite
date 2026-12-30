using System.Xml.Linq;
using NovaOffice.Calc.Engine.IO;

namespace NovaOffice.Slides.Engine.IO;

/// <summary>Abre presentaciones de LibreOffice (.odp): textos, imágenes, tablas, formas, fondos y notas.</summary>
public sealed class OdpReader
{
    private readonly OdfPackage _package;
    private readonly Presentation _result = new() { Theme = SlideThemes.Simple };

    private OdpReader(byte[] bytes) => _package = new OdfPackage(bytes);

    public static Presentation Read(byte[] bytes)
    {
        var reader = new OdpReader(bytes);
        var body = reader._package.Body?.Element(Odf.Office + "presentation") ?? throw new InvalidDataException("El archivo no es una presentación OpenDocument.");
        var p = reader._result;
        p.Title = reader._package.Title;
        p.Author = reader._package.Author;
        var masters = reader._package.Styles.Element(Odf.Office + "master-styles")?.Elements(Odf.Style + "master-page").ToList() ?? new();
        if (masters.FirstOrDefault() is { } first && reader._package.Find("page-layout", (string?)first.Attribute(Odf.Style + "page-layout-name"))?.Element(Odf.Style + "page-layout-properties") is { } layout)
        {
            p.SlideWidth = Math.Clamp(Odf.Points((string?)layout.Attribute(Odf.Fo + "page-width")) ?? 960, 72, 4000);
            p.SlideHeight = Math.Clamp(Odf.Points((string?)layout.Attribute(Odf.Fo + "page-height")) ?? 540, 72, 4000);
        }
        foreach (var page in body.Elements(Odf.Draw + "page"))
            p.Slides.Add(reader.ReadPage(page, masters.FirstOrDefault(m => (string?)m.Attribute(Odf.Style + "name") == (string?)page.Attribute(Odf.Draw + "master-page-name"))));
        if (p.Slides.Count == 0) p.Slides.Add(SlideFactory.Create(p, SlideLayout.Title));
        return p;
    }

    private Slide ReadPage(XElement page, XElement? master)
    {
        var slide = new Slide { Background = PageFill(page) ?? (master is null ? null : PageFill(master)) };
        if (slide.Background == "#FFFFFF") slide.Background = null; // el del tema
        // Dibujos del patrón: aquí van con la diapositiva, porque cada una puede tener el suyo.
        foreach (var e in master?.Elements() ?? Enumerable.Empty<XElement>())
            if (e.Attribute(Odf.Presentation + "class") is null && e.Name != Odf.Presentation + "notes") Add(ReadElement(e, 0), slide);
        foreach (var e in page.Elements()) Add(ReadElement(e, 0), slide);

        // Sólo un título y un subtítulo; el resto de los textos, numerados como cuerpo.
        var body = 0;
        foreach (var s in slide.Elements.OfType<ShapeElement>().Where(s => s.Role is PlaceholderRole.Body or PlaceholderRole.Subtitle)) s.PlaceholderIndex = ++body;
        var roles = slide.Elements.OfType<ShapeElement>().Select(s => s.Role).ToList();
        slide.Layout = roles.Contains(PlaceholderRole.Subtitle) ? SlideLayout.Title : body >= 2 ? SlideLayout.TwoContent : body == 1 ? SlideLayout.TitleAndContent
            : roles.Contains(PlaceholderRole.Title) ? SlideLayout.TitleOnly : SlideLayout.Blank;
        if (slide.Layout == SlideLayout.Title)
            foreach (var s in slide.Elements.OfType<ShapeElement>().Where(s => s.Role == PlaceholderRole.Title)) s.Role = PlaceholderRole.CenteredTitle;

        // LibreOffice pone en blanco el texto sin color propio cuando el fondo es oscuro.
        if (slide.Background is { } back && Convert.ToInt32(back[1..3], 16) * 0.299 + Convert.ToInt32(back[3..5], 16) * 0.587 + Convert.ToInt32(back[5..7], 16) * 0.114 < 100)
            foreach (var run in slide.Elements.OfType<ShapeElement>().Where(s => s.Fill is null).SelectMany(s => s.Text.AllRuns)) run.Color ??= "#FFFFFF";

        slide.Notes = string.Join("\n", page.Element(Odf.Presentation + "notes")?.Descendants(Odf.Draw + "text-box").Elements().Where(e => e.Name == Odf.Text + "p").Select(Odf.PlainText) ?? Array.Empty<string>()).Trim();
        slide.EnsureIds();
        return slide;
    }

    private static void Add(SlideElement? element, Slide slide)
    {
        if (element is null) return;
        element.Id = slide.NextElementId();
        slide.Elements.Add(element);
    }

    private string? PageFill(XElement page)
    {
        var name = (string?)page.Attribute(Odf.Draw + "style-name");
        return _package.Property("drawing-page", name, Odf.Draw + "fill") == "solid" ? Odf.Color(_package.Property("drawing-page", name, Odf.Draw + "fill-color")) : null;
    }

    private static double Attr(XElement e, string name) => Odf.Points((string?)e.Attribute(Odf.Svg + name)) ?? 0;

    private (string Family, string? Name) StyleOf(XElement e) =>
        (string?)e.Attribute(Odf.Presentation + "style-name") is { } p ? ("presentation", p) : ("graphic", (string?)e.Attribute(Odf.Draw + "style-name"));

    private SlideElement? ReadElement(XElement e, int depth)
    {
        if (e.Name.Namespace != Odf.Draw || depth > 20) return null;
        SlideElement? result;
        if (e.Name.LocalName == "g")
        {
            var group = new GroupElement();
            foreach (var child in e.Elements())
                if (ReadElement(child, depth + 1) is { } inner) group.Children.Add(inner);
            if (group.Children.Count == 0) return null;
            group.FitToChildren();
            return group;
        }
        if (e.Name.LocalName is "line" or "connector")
        {
            double x1 = Attr(e, "x1"), y1 = Attr(e, "y1"), x2 = Attr(e, "x2"), y2 = Attr(e, "y2");
            var line = SlideFactory.Shape(ShapeGeometry.Line, Math.Min(x1, x2), Math.Min(y1, y2), Math.Abs(x2 - x1), Math.Abs(y2 - y1));
            (line.FlipH, line.FlipV) = (x2 < x1, y2 < y1);
            Paint(line, e);
            line.Fill = null;
            line.LineColor ??= "tx1";
            return line;
        }
        if (e.Name.LocalName == "frame")
        {
            var image = e.Elements(Odf.Draw + "image").Select(i => _package.File((string?)i.Attribute(Odf.Xlink + "href"))).FirstOrDefault(d => d is { Length: > 0 });
            if (e.Element(Odf.Table + "table") is { } table) result = ReadTable(table);
            else if (e.Element(Odf.Draw + "text-box") is { } box) result = ReadText(e, box);
            else result = image is null ? null : new PictureElement { Data = image, ContentType = OdfPackage.ImageType(image), Description = (string?)e.Element(Odf.Svg + "desc") };
        }
        else
        {
            ShapeGeometry? geometry = e.Name.LocalName switch
            {
                "rect" => (string?)e.Attribute(Odf.Draw + "corner-radius") is not null ? ShapeGeometry.RoundRectangle : ShapeGeometry.Rectangle,
                "ellipse" or "circle" => ShapeGeometry.Ellipse,
                "custom-shape" => Geometry((string?)e.Element(Odf.Draw + "enhanced-geometry")?.Attribute(Odf.Draw + "type")),
                _ => null,
            };
            if (geometry is not { } g) return null;
            var shape = new ShapeElement { Geometry = g, Text = Text(e, e, PlaceholderRole.None) };
            Paint(shape, e);
            result = shape;
        }
        if (result is null) return null;
        result.Name = (string?)e.Attribute(Odf.Draw + "name") ?? "";
        (result.X, result.Y, result.Width, result.Height) = (Attr(e, "x"), Attr(e, "y"), Math.Max(1, Attr(e, "width")), Math.Max(1, Attr(e, "height")));
        Transform(result, (string?)e.Attribute(Odf.Draw + "transform"));
        if (result is TableElement t)
        {
            var scale = result.Width / Math.Max(1, t.ColumnWidths.Sum());
            for (var i = 0; i < t.ColumnWidths.Count; i++) t.ColumnWidths[i] *= scale;
            result.Height = Math.Max(result.Height, t.RowHeights.Sum());
        }
        return result;
    }

    /// <summary>«rotate (0.5) translate (3cm 2cm)»: gira sobre la esquina y luego mueve.</summary>
    private static void Transform(SlideElement e, string? transform)
    {
        if (transform is null) return;
        var numbers = System.Text.RegularExpressions.Regex.Match(transform, @"rotate\s*\(\s*([-\d.eE]+)\s*\)\s*translate\s*\(\s*(\S+?)[\s,]+(\S+?)\s*\)");
        if (!numbers.Success || !double.TryParse(numbers.Groups[1].Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var angle)) return;
        double x = Odf.Points(numbers.Groups[2].Value) ?? 0, y = Odf.Points(numbers.Groups[3].Value) ?? 0;
        // El centro del rectángulo girado (en sentido antihorario) es el centro de la forma sin girar.
        double cx = e.Width / 2, cy = e.Height / 2;
        e.X = x + cx * Math.Cos(angle) + cy * Math.Sin(angle) - cx;
        e.Y = y - cx * Math.Sin(angle) + cy * Math.Cos(angle) - cy;
        e.Rotation = ((-angle * 180 / Math.PI) % 360 + 360) % 360;
    }

    private static ShapeGeometry Geometry(string? type) => type switch
    {
        "round-rectangle" => ShapeGeometry.RoundRectangle, "ellipse" => ShapeGeometry.Ellipse, "isosceles-triangle" => ShapeGeometry.Triangle, "right-triangle" => ShapeGeometry.RightTriangle,
        "diamond" => ShapeGeometry.Diamond, "parallelogram" => ShapeGeometry.Parallelogram, "trapezoid" => ShapeGeometry.Trapezoid, "pentagon-right" => ShapeGeometry.Pentagon,
        "hexagon" => ShapeGeometry.Hexagon, "octagon" => ShapeGeometry.Octagon, "chevron" => ShapeGeometry.Chevron, "right-arrow" => ShapeGeometry.RightArrow, "left-arrow" => ShapeGeometry.LeftArrow,
        "up-arrow" => ShapeGeometry.UpArrow, "down-arrow" => ShapeGeometry.DownArrow, "star5" => ShapeGeometry.Star5, "heart" => ShapeGeometry.Heart, "cross" => ShapeGeometry.Plus,
        "round-rectangular-callout" or "rectangular-callout" or "round-callout" => ShapeGeometry.Callout,
        _ => Ns.Geometry(type?.StartsWith("ooxml-") == true ? type[6..] : "rect"),
    };

    private void Paint(ShapeElement shape, XElement source)
    {
        var (family, name) = StyleOf(source);
        var fill = _package.Property(family, name, Odf.Draw + "fill");
        shape.Fill = fill is "solid" or null && !shape.IsLine && Odf.Color(_package.Property(family, name, Odf.Draw + "fill-color")) is { } color && (fill == "solid" || source.Name.LocalName != "frame") ? color : null;
        var stroke = _package.Property(family, name, Odf.Draw + "stroke");
        shape.LineColor = stroke is "solid" or "dash" || stroke is null && source.Name.LocalName != "frame" ? Odf.Color(_package.Property(family, name, Odf.Svg + "stroke-color")) ?? "tx1" : null;
        shape.LineWidth = Math.Clamp(Odf.Points(_package.Property(family, name, Odf.Svg + "stroke-width")) ?? 1, 0.5, 100);
    }

    private ShapeElement? ReadText(XElement frame, XElement box)
    {
        var role = (string?)frame.Attribute(Odf.Presentation + "class") switch
        {
            "title" => PlaceholderRole.Title, "subtitle" => PlaceholderRole.Subtitle, "outline" or "text" => PlaceholderRole.Body,
            "header" or "footer" or "date-time" or "page-number" or "notes" => (PlaceholderRole?)null, _ => PlaceholderRole.None,
        };
        if (role is null) return null;
        var shape = new ShapeElement { Role = role.Value };
        // Un marcador sin rellenar guarda el texto de ayuda: no es contenido.
        shape.Text = (string?)frame.Attribute(Odf.Presentation + "placeholder") == "true" ? new TextBody { Paragraphs = { new TextParagraph() } } : Text(box, frame, role.Value);
        Paint(shape, frame);
        return shape;
    }

    // ─────────────────────────────── Texto ───────────────────────────────

    private TextBody Text(XElement container, XElement styled, PlaceholderRole role)
    {
        var (family, name) = StyleOf(styled);
        var body = new TextBody
        {
            Anchor = _package.Property(family, name, Odf.Draw + "textarea-vertical-align") switch { "middle" => VerticalAnchor.Middle, "bottom" => VerticalAnchor.Bottom, _ => VerticalAnchor.Top },
        };
        ReadParagraphs(container, body, new[] { (family, name) }, BulletKind.None, 0, null, role);
        if (body.Paragraphs.Count == 0) body.Paragraphs.Add(new TextParagraph());
        return body;
    }

    private void ReadParagraphs(XElement container, TextBody body, (string Family, string? Name)[] styles, BulletKind bullet, int level, string? listStyle, PlaceholderRole role)
    {
        foreach (var e in container.Elements())
        {
            if (e.Name == Odf.Text + "p" || e.Name == Odf.Text + "h")
            {
                var chain = styles.Append(("paragraph", (string?)e.Attribute(Odf.Text + "style-name"))).ToArray();
                var p = new TextParagraph
                {
                    Bullet = bullet, Level = Math.Clamp(level, 0, 8),
                    Align = Prop(chain, Odf.Fo + "text-align") switch { "center" => TextAlign.Center, "end" or "right" => TextAlign.Right, "justify" => TextAlign.Justify, _ => TextAlign.Left },
                };
                var afterSpace = true;
                ReadRuns(e, p, chain, role, ref afterSpace);
                body.Paragraphs.Add(p);
            }
            else if (e.Name == Odf.Text + "list")
            {
                var style = (string?)e.Attribute(Odf.Text + "style-name") ?? listStyle;
                var definition = _package.Find("list-style", style)?.Elements().FirstOrDefault(l => (string?)l.Attribute(Odf.Text + "level") == (level + 1).ToString());
                var kind = definition?.Name.LocalName == "list-level-style-number" ? BulletKind.Number : BulletKind.Bullet;
                foreach (var item in e.Elements())
                {
                    // Un «encabezado» de lista no lleva viñeta. Las sublistas suben un nivel.
                    var own = item.Name == Odf.Text + "list-header" || TextDefaults.IsHeading(role) || role == PlaceholderRole.Subtitle ? BulletKind.None : kind;
                    foreach (var child in item.Elements())
                    {
                        var wrapper = new XElement("w", child);
                        ReadParagraphs(wrapper, body, styles, own, child.Name == Odf.Text + "list" ? level + 1 : level, style, role);
                    }
                }
            }
        }
    }

    private string? Prop((string Family, string? Name)[] styles, XName property)
    {
        for (var i = styles.Length - 1; i >= 0; i--)
            if (_package.Property(styles[i].Family, styles[i].Name, property, includeDefault: false) is { } value) return value;
        return null;
    }

    private void ReadRuns(XElement parent, TextParagraph target, (string Family, string? Name)[] styles, PlaceholderRole role, ref bool afterSpace)
    {
        foreach (var node in parent.Nodes())
        {
            string? text = null;
            if (node is XText t) text = Odf.Collapse(t.Value, afterSpace);
            else if (node is XElement e)
            {
                if (e.Name == Odf.Text + "s") text = new string(' ', Odf.Count(e, Odf.Text + "c", 1000));
                else if (e.Name == Odf.Text + "tab") text = "\t";
                else if (e.Name == Odf.Text + "line-break") text = "\v";
                else if (e.Name == Odf.Text + "span") ReadRuns(e, target, styles.Append(("text", (string?)e.Attribute(Odf.Text + "style-name"))).ToArray(), role, ref afterSpace);
                else if (e.Name.Namespace == Odf.Text) ReadRuns(e, target, styles, role, ref afterSpace);
            }
            if (string.IsNullOrEmpty(text)) continue;
            afterSpace = text[^1] is ' ' or '\v' && node is XText;
            var size = Odf.Points(Prop(styles, Odf.Fo + "font-size"));
            var color = Odf.Color(Prop(styles, Odf.Fo + "color"));
            target.Runs.Add(new TextRun
            {
                Text = text,
                Bold = Prop(styles, Odf.Fo + "font-weight") is "bold" or "600" or "700" or "800" or "900",
                Italic = Prop(styles, Odf.Fo + "font-style") is "italic" or "oblique",
                Underline = Prop(styles, Odf.Style + "text-underline-style") is not (null or "none"),
                Strike = Prop(styles, Odf.Style + "text-line-through-style") is not (null or "none"),
                Size = size is >= 1 and <= 400 && Math.Abs(size.Value - TextDefaults.Size(role, target.Level)) > 0.1 ? Math.Round(size.Value, 1) : null,
                Color = color,
                Font = (Prop(styles, Odf.Style + "font-name") ?? Prop(styles, Odf.Fo + "font-family"))?.Trim('\''),
            });
        }
    }

    private TableElement? ReadTable(XElement source)
    {
        var columns = source.Elements(Odf.Table + "table-column").SelectMany(c => Enumerable.Repeat(
            Odf.Points(_package.Property("table-column", (string?)c.Attribute(Odf.Table + "style-name"), Odf.Style + "column-width")) ?? 100, Odf.Count(c, Odf.Table + "number-columns-repeated", 50))).Take(50).ToList();
        var rows = source.Elements(Odf.Table + "table-row").ToList();
        if (columns.Count == 0 || rows.Count == 0) return null;
        var table = new TableElement { ColumnWidths = columns, HeaderRow = (string?)source.Attribute(Odf.Table + "use-first-row-styles") == "true", BandedRows = (string?)source.Attribute(Odf.Table + "use-banding-rows-styles") == "true" };
        foreach (var tr in rows)
        {
            table.RowHeights.Add(Math.Max(10, Odf.Points(_package.Property("table-row", (string?)tr.Attribute(Odf.Table + "style-name"), Odf.Style + "row-height")) ?? 30));
            var cells = new List<TableCell>();
            foreach (var tc in tr.Elements().Where(c => c.Name.LocalName is "table-cell" or "covered-table-cell"))
            {
                var name = (string?)tc.Attribute(Odf.Table + "style-name");
                var cell = new TableCell { Fill = Odf.Color(_package.Property("table-cell", name, Odf.Draw + "fill-color") ?? _package.Property("table-cell", name, Odf.Fo + "background-color")) };
                cell.Text.Paragraphs.Clear();
                ReadParagraphs(tc, cell.Text, new[] { ("table-cell", name) }, BulletKind.None, 0, null, PlaceholderRole.None);
                if (cell.Text.Paragraphs.Count == 0) cell.Text.Paragraphs.Add(new TextParagraph());
                cells.Add(cell);
            }
            while (cells.Count < columns.Count) cells.Add(new TableCell { Text = TextBody.Of("") });
            table.Rows.Add(cells.Take(columns.Count).ToList());
        }
        return table;
    }
}
