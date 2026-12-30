using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Calc.Engine.IO;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace NovaOffice.Slides.Engine.IO;

/// <summary>Espacios de nombres y utilidades comunes a la lectura y la escritura de .pptx.</summary>
internal static class Ns
{
    public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    public static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    public const string TableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";
    public const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string MediaExtUri = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";

    public const double EmuPerPoint = 12700;

    public static long Emu(double points) => (long)Math.Round(points * EmuPerPoint);

    public static double Pt(string? emu) =>
        long.TryParse(emu, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v / EmuPerPoint : 0;

    public static string I(long v) => v.ToString(CultureInfo.InvariantCulture);

    public static readonly (ShapeGeometry Geometry, string Preset)[] Presets =
    {
        (ShapeGeometry.Rectangle, "rect"), (ShapeGeometry.RoundRectangle, "roundRect"), (ShapeGeometry.Ellipse, "ellipse"),
        (ShapeGeometry.Triangle, "triangle"), (ShapeGeometry.RightTriangle, "rtTriangle"), (ShapeGeometry.Diamond, "diamond"),
        (ShapeGeometry.Parallelogram, "parallelogram"), (ShapeGeometry.Trapezoid, "trapezoid"), (ShapeGeometry.Pentagon, "pentagon"),
        (ShapeGeometry.Hexagon, "hexagon"), (ShapeGeometry.Octagon, "octagon"), (ShapeGeometry.Chevron, "chevron"),
        (ShapeGeometry.RightArrow, "rightArrow"), (ShapeGeometry.LeftArrow, "leftArrow"), (ShapeGeometry.UpArrow, "upArrow"),
        (ShapeGeometry.DownArrow, "downArrow"), (ShapeGeometry.Star5, "star5"), (ShapeGeometry.Heart, "heart"),
        (ShapeGeometry.Plus, "plus"), (ShapeGeometry.Callout, "wedgeRoundRectCallout"), (ShapeGeometry.Line, "line"),
    };

    public static string Preset(ShapeGeometry g) => g == ShapeGeometry.Arrow ? "line" : Presets.First(p => p.Geometry == g).Preset;

    public static ShapeGeometry Geometry(string? preset) => preset switch
    {
        null => ShapeGeometry.Rectangle,
        "flowChartProcess" or "snip1Rect" => ShapeGeometry.Rectangle,
        "flowChartAlternateProcess" or "round1Rect" or "round2SameRect" => ShapeGeometry.RoundRectangle,
        "flowChartConnector" => ShapeGeometry.Ellipse,
        "flowChartDecision" => ShapeGeometry.Diamond,
        "homePlate" => ShapeGeometry.Pentagon,
        "straightConnector1" or "bentConnector3" or "curvedConnector3" => ShapeGeometry.Line,
        "wedgeRectCallout" or "wedgeEllipseCallout" or "cloudCallout" => ShapeGeometry.Callout,
        "star4" or "star6" or "star7" or "star8" or "star10" or "star12" or "star16" or "star24" or "star32" => ShapeGeometry.Star5,
        _ => Presets.FirstOrDefault(p => p.Preset == preset) is { Preset: not null } m ? m.Geometry : ShapeGeometry.Rectangle,
    };

    public static XElement Color(string color)
    {
        var slash = color.IndexOf('/');
        if (slash > 0 && int.TryParse(color[(slash + 1)..], out var pct))
        {
            // Tono claro: lumMod/lumOff como hace PowerPoint con sus "Énfasis 1, 80 % más claro".
            var inner = Color(color[..slash]);
            inner.Add(new XElement(A + "lumMod", new XAttribute("val", I(pct * 1000L))),
                new XElement(A + "lumOff", new XAttribute("val", I((100 - pct) * 1000L))));
            return inner;
        }
        return color.StartsWith('#')
            ? new XElement(A + "srgbClr", new XAttribute("val", color.Substring(1, 6).ToUpperInvariant()))
            : new XElement(A + "schemeClr", new XAttribute("val", color));
    }

    public static XElement Solid(string color) => new(A + "solidFill", Color(color));

    public static XElement Xfrm(XNamespace ns, double x, double y, double w, double h, double rotation = 0, bool flipH = false, bool flipV = false, bool group = false)
    {
        var xfrm = new XElement(ns + "xfrm");
        if (Math.Abs(rotation) > 0.01) xfrm.Add(new XAttribute("rot", I((long)Math.Round(rotation * 60000))));
        if (flipH) xfrm.Add(new XAttribute("flipH", "1"));
        if (flipV) xfrm.Add(new XAttribute("flipV", "1"));
        xfrm.Add(new XElement(A + "off", new XAttribute("x", I(Emu(x))), new XAttribute("y", I(Emu(y)))),
            new XElement(A + "ext", new XAttribute("cx", I(Math.Max(0, Emu(w)))), new XAttribute("cy", I(Math.Max(0, Emu(h))))));
        if (group)
            xfrm.Add(new XElement(A + "chOff", new XAttribute("x", I(Emu(x))), new XAttribute("y", I(Emu(y)))),
                new XElement(A + "chExt", new XAttribute("cx", I(Math.Max(0, Emu(w)))), new XAttribute("cy", I(Math.Max(0, Emu(h))))));
        return xfrm;
    }

    public static void Feed(OpenXmlPart part, XElement root)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root).Save(stream, SaveOptions.DisableFormatting);
    }

    public static XElement Root(XName name, params object[] content)
    {
        var root = new XElement(name,
            new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "r", R.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName));
        root.Add(content);
        return root;
    }

    public static string LayoutType(SlideLayout layout) => layout switch
    {
        SlideLayout.Title => "title",
        SlideLayout.TitleAndContent => "obj",
        SlideLayout.SectionHeader => "secHead",
        SlideLayout.TwoContent => "twoObj",
        SlideLayout.Comparison => "twoTxTwoObj",
        SlideLayout.TitleOnly => "titleOnly",
        _ => "blank",
    };
}

/// <summary>
/// Guarda una <see cref="Presentation"/> como .pptx (PresentationML): tema, patrón con un diseño por tipo,
/// diapositivas con marcadores, formas, texto con formato, imágenes, tablas, gráficos con su libro de datos,
/// video y audio incrustados, grupos, notas del orador, transiciones y animaciones de entrada.
/// </summary>
public static class PptxWriter
{
    private static readonly XNamespace P = Ns.P, A = Ns.A, R = Ns.R;
    private const uint MasterId = 2147483648;

    public static byte[] ToBytes(Presentation presentation, bool asTemplate = false)
    {
        using var ms = new MemoryStream();
        Write(presentation, ms, asTemplate);
        return ms.ToArray();
    }

    public static void Write(Presentation presentation, Stream output, bool asTemplate = false)
    {
        using var buffer = new MemoryStream();
        using (var doc = PresentationDocument.Create(buffer, asTemplate ? PresentationDocumentType.Template : PresentationDocumentType.Presentation))
        {
            var theme = presentation.Theme;
            var pres = doc.AddPresentationPart();

            // Patrón, tema y diseños.
            var master = pres.AddNewPart<SlideMasterPart>();
            var themePart = master.AddNewPart<ThemePart>();
            pres.AddPart(themePart);
            Ns.Feed(themePart, ThemeXml(theme));

            var layouts = new Dictionary<SlideLayout, SlideLayoutPart>();
            var layoutIds = new List<XElement>();
            var nextLayoutId = MasterId + 1;
            foreach (var (layout, name) in SlideFactory.Layouts)
            {
                var part = master.AddNewPart<SlideLayoutPart>();
                part.AddPart(master);
                Ns.Feed(part, LayoutXml(presentation, layout, name));
                layouts[layout] = part;
                layoutIds.Add(new XElement(P + "sldLayoutId", new XAttribute("id", nextLayoutId++), new XAttribute(R + "id", master.GetIdOfPart(part))));
            }
            Ns.Feed(master, MasterXml(presentation, layoutIds, new SlideWriteContext(doc, master, presentation)));

            // Patrón de notas (necesario para guardar las notas del orador).
            var notesMaster = pres.AddNewPart<NotesMasterPart>();
            var notesTheme = notesMaster.AddNewPart<ThemePart>();
            Ns.Feed(notesTheme, ThemeXml(theme));
            Ns.Feed(notesMaster, NotesMasterXml(theme));

            var slideIds = new List<XElement>();
            uint nextSlideId = 256;
            foreach (var slide in presentation.Slides)
            {
                slide.EnsureIds();
                var part = pres.AddNewPart<SlidePart>();
                part.AddPart(layouts[slide.Layout]);
                var context = new SlideWriteContext(doc, part, presentation);
                Ns.Feed(part, SlideXml(slide, context));
                if (slide.Notes.Length > 0)
                {
                    var notesPart = part.AddNewPart<NotesSlidePart>();
                    notesPart.AddPart(notesMaster);
                    notesPart.AddPart(part);
                    Ns.Feed(notesPart, NotesSlideXml(slide.Notes));
                }
                slideIds.Add(new XElement(P + "sldId", new XAttribute("id", nextSlideId++), new XAttribute(R + "id", pres.GetIdOfPart(part))));
            }

            var props = pres.AddNewPart<PresentationPropertiesPart>();
            Ns.Feed(props, Ns.Root(P + "presentationPr"));
            var view = pres.AddNewPart<ViewPropertiesPart>();
            Ns.Feed(view, Ns.Root(P + "viewPr", new XElement(P + "gridSpacing", new XAttribute("cx", "76200"), new XAttribute("cy", "76200"))));
            var tableStyles = pres.AddNewPart<TableStylesPart>();
            Ns.Feed(tableStyles, new XElement(A + "tblStyleLst", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName),
                new XAttribute("def", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")));

            var root = Ns.Root(P + "presentation", new XAttribute("saveSubsetFonts", "1"),
                new XElement(P + "sldMasterIdLst", new XElement(P + "sldMasterId", new XAttribute("id", MasterId), new XAttribute(R + "id", pres.GetIdOfPart(master)))),
                new XElement(P + "notesMasterIdLst", new XElement(P + "notesMasterId", new XAttribute(R + "id", pres.GetIdOfPart(notesMaster)))));
            if (slideIds.Count > 0) root.Add(new XElement(P + "sldIdLst", slideIds));
            root.Add(new XElement(P + "sldSz", new XAttribute("cx", Ns.I(Ns.Emu(presentation.SlideWidth))), new XAttribute("cy", Ns.I(Ns.Emu(presentation.SlideHeight)))),
                new XElement(P + "notesSz", new XAttribute("cx", "6858000"), new XAttribute("cy", "9144000")),
                new XElement(P + "defaultTextStyle", Enumerable.Range(1, 5).Select(l => new XElement(A + $"lvl{l}pPr",
                    new XAttribute("marL", Ns.I((l - 1) * 457200L)), new XAttribute("algn", "l"),
                    new XElement(A + "defRPr", new XAttribute("sz", "1800"), Ns.Solid("tx1"), new XElement(A + "latin", new XAttribute("typeface", "+mn-lt")))))));
            Ns.Feed(pres, root);

            var core = doc.PackageProperties;
            core.Title = presentation.Title.Length > 0 ? presentation.Title : presentation.Slides.FirstOrDefault()?.TitleText ?? "";
            core.Creator = presentation.Author;
            core.Created = DateTime.UtcNow;
            core.Modified = DateTime.UtcNow;
        }
        buffer.Position = 0;
        buffer.CopyTo(output);
    }

    private sealed class SlideWriteContext
    {
        public SlideWriteContext(PresentationDocument doc, OpenXmlPart part, Presentation presentation)
        {
            Doc = doc;
            Part = part;
            Presentation = presentation;
        }

        public PresentationDocument Doc { get; }
        public OpenXmlPart Part { get; }
        public Presentation Presentation { get; }
        public SlideTheme Theme => Presentation.Theme;
        public Dictionary<byte[], string> Images { get; } = new(ReferenceEqualityComparer.Instance);

        public string ImageId(byte[] data, string contentType)
        {
            if (Images.TryGetValue(data, out var id)) return id;
            var type = NormalizeImageType(contentType);
            var image = Part is SlideMasterPart master ? master.AddImagePart(type) : ((SlidePart)Part).AddImagePart(type);
            using (var s = new MemoryStream(data)) image.FeedData(s);
            id = Part.GetIdOfPart(image);
            Images[data] = id;
            return id;
        }

        private static string NormalizeImageType(string contentType) => contentType switch
        {
            "image/jpg" => "image/jpeg",
            "image/png" or "image/jpeg" or "image/gif" or "image/bmp" or "image/tiff" or "image/x-emf" or "image/x-wmf" or "image/svg+xml" => contentType,
            _ => "image/png",
        };
    }

    // ─────────────────────────────── Tema ───────────────────────────────

    private static XElement ThemeXml(SlideTheme t)
    {
        XElement Clr(string name, string hex) => new(A + name, new XElement(A + "srgbClr", new XAttribute("val", hex[1..])));
        XElement Fonts(string name, string latin) => new(A + name, new XElement(A + "latin", new XAttribute("typeface", latin)),
            new XElement(A + "ea", new XAttribute("typeface", "")), new XElement(A + "cs", new XAttribute("typeface", "")));
        XElement Three(XName list, Func<int, XElement> item) => new(list, Enumerable.Range(0, 3).Select(item));

        return new XElement(A + "theme", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute("name", t.Name),
            new XElement(A + "themeElements",
                new XElement(A + "clrScheme", new XAttribute("name", t.Name),
                    Clr("dk1", t.Dark1), Clr("lt1", t.Light1), Clr("dk2", t.Dark2), Clr("lt2", t.Light2),
                    Clr("accent1", t.Accents[0]), Clr("accent2", t.Accents[1]), Clr("accent3", t.Accents[2]),
                    Clr("accent4", t.Accents[3]), Clr("accent5", t.Accents[4]), Clr("accent6", t.Accents[5]),
                    Clr("hlink", "#0563C1"), Clr("folHlink", "#954F72")),
                new XElement(A + "fontScheme", new XAttribute("name", t.Name), Fonts("majorFont", t.MajorFont), Fonts("minorFont", t.MinorFont)),
                new XElement(A + "fmtScheme", new XAttribute("name", t.Name),
                    Three(A + "fillStyleLst", _ => Ns.Solid("phClr")),
                    Three(A + "lnStyleLst", i => new XElement(A + "ln", new XAttribute("w", Ns.I(6350L * (i + 1))), Ns.Solid("phClr"))),
                    Three(A + "effectStyleLst", _ => new XElement(A + "effectStyle", new XElement(A + "effectLst"))),
                    Three(A + "bgFillStyleLst", _ => Ns.Solid("phClr")))),
            new XElement(A + "objectDefaults"),
            new XElement(A + "extraClrSchemeLst"));
    }

    // ─────────────────────────────── Patrón y diseños ───────────────────────────────

    private static XElement ClrMap(SlideTheme t) => new(P + "clrMap",
        new XAttribute("bg1", t.IsDark ? "dk1" : "lt1"), new XAttribute("tx1", t.IsDark ? "lt1" : "dk1"),
        new XAttribute("bg2", t.IsDark ? "dk2" : "lt2"), new XAttribute("tx2", t.IsDark ? "lt2" : "dk2"),
        new XAttribute("accent1", "accent1"), new XAttribute("accent2", "accent2"), new XAttribute("accent3", "accent3"),
        new XAttribute("accent4", "accent4"), new XAttribute("accent5", "accent5"), new XAttribute("accent6", "accent6"),
        new XAttribute("hlink", "hlink"), new XAttribute("folHlink", "folHlink"));

    private static XElement GroupProps() => new(P + "nvGrpSpPr",
        new XElement(P + "cNvPr", new XAttribute("id", "1"), new XAttribute("name", "")),
        new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr"));

    private static XElement EmptyGroupShapeProps() => new(P + "grpSpPr",
        new XElement(A + "xfrm",
            new XElement(A + "off", new XAttribute("x", "0"), new XAttribute("y", "0")), new XElement(A + "ext", new XAttribute("cx", "0"), new XAttribute("cy", "0")),
            new XElement(A + "chOff", new XAttribute("x", "0"), new XAttribute("y", "0")), new XElement(A + "chExt", new XAttribute("cx", "0"), new XAttribute("cy", "0"))));

    private static XElement Background(string? color, string? gradientTo)
    {
        XElement fill = gradientTo is null
            ? Ns.Solid(color ?? "bg1")
            : new XElement(A + "gradFill", new XAttribute("rotWithShape", "1"),
                new XElement(A + "gsLst",
                    new XElement(A + "gs", new XAttribute("pos", "0"), Ns.Color(color ?? "bg1")),
                    new XElement(A + "gs", new XAttribute("pos", "100000"), Ns.Color(gradientTo))),
                new XElement(A + "lin", new XAttribute("ang", "5400000"), new XAttribute("scaled", "0")));
        return new XElement(P + "bg", new XElement(P + "bgPr", fill, new XElement(A + "effectLst")));
    }

    private static XElement PlaceholderTag(PlaceholderRole role, int index) => role switch
    {
        PlaceholderRole.CenteredTitle => new XElement(P + "ph", new XAttribute("type", "ctrTitle")),
        PlaceholderRole.Title => new XElement(P + "ph", new XAttribute("type", "title")),
        PlaceholderRole.Subtitle => new XElement(P + "ph", new XAttribute("type", "subTitle"), new XAttribute("idx", Math.Max(1, index))),
        _ => new XElement(P + "ph", new XAttribute("type", "body"), new XAttribute("idx", Math.Max(1, index))),
    };

    private static XElement PlaceholderShape(int id, ShapeElement ph, bool master)
    {
        var level = ph.Role is PlaceholderRole.Body ? new[] { 0, 1, 2 } : new[] { 0 };
        var paragraphs = master && ph.Role == PlaceholderRole.Body
            ? level.Select(l => new XElement(A + "p", new XElement(A + "pPr", new XAttribute("lvl", l)),
                new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", "es-DO")), new XElement(A + "t", l switch
                {
                    0 => "Haga clic para modificar los estilos de texto del patrón",
                    1 => "Segundo nivel",
                    _ => "Tercer nivel",
                })))).ToArray()
            : new[] { new XElement(A + "p", new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", "es-DO")),
                new XElement(A + "t", SlideFactory.Prompt(ph.Role)))) };

        var defaults = ph.Text.Paragraphs.FirstOrDefault() ?? new TextParagraph();
        var lstStyle = new XElement(A + "lstStyle");
        if (!master)
        {
            var lvl1 = new XElement(A + "lvl1pPr", new XAttribute("algn", Align(defaults.Align)));
            if (defaults.Bullet == BulletKind.None) lvl1.Add(new XElement(A + "buNone"));
            var sz = TextDefaults.Size(ph.Role);
            lvl1.Add(new XElement(A + "defRPr", new XAttribute("sz", Ns.I((long)(sz * 100))),
                defaults.Runs.FirstOrDefault()?.Bold == true ? new XAttribute("b", "1") : null));
            lstStyle.Add(lvl1);
        }

        return new XElement(P + "sp",
            new XElement(P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", ph.Name)),
                new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", "1"))),
                new XElement(P + "nvPr", PlaceholderTag(ph.Role, ph.PlaceholderIndex))),
            new XElement(P + "spPr", Ns.Xfrm(A, ph.X, ph.Y, ph.Width, ph.Height),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))),
            new XElement(P + "txBody",
                new XElement(A + "bodyPr", new XAttribute("anchor", Anchor(ph.Text.Anchor)), new XElement(A + "normAutofit")),
                lstStyle, paragraphs));
    }

    /// <summary>Formas decorativas del tema (se dibujan detrás de todas las diapositivas).</summary>
    public static IEnumerable<ShapeElement> DecorationShapes(SlideTheme theme, double width, double height)
    {
        switch (theme.Decoration)
        {
            case ThemeDecoration.BottomBar:
                yield return Deco(ShapeGeometry.Rectangle, 0, height - 10, width, 10, "accent1");
                yield return Deco(ShapeGeometry.Rectangle, 0, height - 13, width * 0.28, 3, "accent2");
                break;
            case ThemeDecoration.LeftBar:
                yield return Deco(ShapeGeometry.Rectangle, 0, 0, 14, height, "accent1");
                yield return Deco(ShapeGeometry.Rectangle, 14, 0, 4, height, "accent2");
                break;
            case ThemeDecoration.TopBand:
                yield return Deco(ShapeGeometry.Rectangle, 0, 0, width, 12, "accent1");
                yield return Deco(ShapeGeometry.Rectangle, 0, 12, width, 3, "accent2");
                break;
            case ThemeDecoration.Corner:
                var big = Deco(ShapeGeometry.RightTriangle, width - 150, height - 150, 150, 150, "accent1");
                big.FlipH = true;
                yield return big;
                var small = Deco(ShapeGeometry.RightTriangle, width - 90, height - 90, 90, 90, "accent2");
                small.FlipH = true;
                yield return small;
                break;
        }
    }

    private static ShapeElement Deco(ShapeGeometry g, double x, double y, double w, double h, string fill) => new()
    {
        Geometry = g, X = x, Y = y, Width = w, Height = h, Fill = fill, Name = DecorationName, Text = new TextBody(),
    };

    public const string DecorationName = "Decoración del tema";
    private const string FooterName = "Pie de página", NumberName = "Número de diapositiva";

    /// <summary>Lo que se dibuja detrás del contenido de una diapositiva: adorno del tema, dibujos del patrón, pie y número.</summary>
    public static List<SlideElement> BackgroundElements(Slide slide, Presentation presentation)
    {
        var list = new List<SlideElement>();
        if (!slide.HideMasterShapes)
        {
            list.AddRange(DecorationShapes(presentation.Theme, presentation.SlideWidth, presentation.SlideHeight));
            if (!ReferenceEquals(slide, presentation.Master)) list.AddRange(presentation.Master.Elements);
        }
        list.AddRange(FooterShapes(presentation, slide, presentation.Slides.IndexOf(slide) + 1));
        return list;
    }

    private static IEnumerable<ShapeElement> FooterShapes(Presentation presentation, Slide? slide, int number)
    {
        var (footer, width, height) = (presentation.Footer, presentation.SlideWidth, presentation.SlideHeight);
        var all = slide is null; // el patrón y los diseños llevan siempre los dos marcadores
        if (slide is not null && !footer.AppliesTo(slide)) yield break;
        var right = width - (presentation.Theme.Decoration == ThemeDecoration.Corner ? 160 : 60);
        ShapeElement Shape(string name, string text, double x, double w, TextAlign align)
        {
            var paragraph = TextParagraph.Of(text, align);
            foreach (var run in paragraph.Runs) run.Size = 12;
            return new ShapeElement { Name = name, X = x, Y = height - 42, Width = w, Height = 26, Text = new TextBody { Anchor = VerticalAnchor.Middle, Paragraphs = { paragraph } } };
        }
        if (all || footer.Text.Length > 0) yield return Shape(FooterName, footer.Text, 60, right - 160, TextAlign.Left);
        if (all || footer.ShowNumber) yield return Shape(NumberName, number > 0 ? Ns.I(number) : "‹Nº›", right - 90, 90, TextAlign.Right);
    }

    private static XElement FooterXml(int id, ShapeElement shape)
    {
        var number = shape.Name == NumberName;
        var text = string.Concat(shape.Text.Paragraphs[0].Runs.Select(r => r.Text));
        var properties = new XElement(A + "rPr", new XAttribute("lang", "es-DO"), new XAttribute("sz", "1200"));
        return new XElement(P + "sp",
            new XElement(P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", shape.Name)),
                new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", "1"))),
                new XElement(P + "nvPr", new XElement(P + "ph", new XAttribute("type", number ? "sldNum" : "ftr"), new XAttribute("sz", "quarter"), new XAttribute("idx", number ? "12" : "11")))),
            new XElement(P + "spPr", Ns.Xfrm(A, shape.X, shape.Y, shape.Width, shape.Height), new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))),
            new XElement(P + "txBody", new XElement(A + "bodyPr", new XAttribute("anchor", "ctr")),
                new XElement(A + "lstStyle", new XElement(A + "lvl1pPr", new XAttribute("algn", number ? "r" : "l"), new XElement(A + "defRPr", new XAttribute("sz", "1200")))),
                new XElement(A + "p", number
                    ? new XElement(A + "fld", new XAttribute("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"), new XAttribute("type", "slidenum"), properties, new XElement(A + "t", text))
                    : text.Length > 0 ? new XElement(A + "r", properties, new XElement(A + "t", text)) : new XElement(A + "endParaRPr", new XAttribute("lang", "es-DO"), new XAttribute("sz", "1200")))));
    }

    private static XElement MasterXml(Presentation presentation, List<XElement> layoutIds, SlideWriteContext context)
    {
        var t = presentation.Theme;
        var tree = new XElement(P + "spTree", GroupProps(), EmptyGroupShapeProps());
        var id = 2;
        foreach (var deco in DecorationShapes(t, presentation.SlideWidth, presentation.SlideHeight))
        {
            deco.Id = id++;
            tree.Add(ShapeXml(deco, context));
        }
        foreach (var ph in SlideFactory.Placeholders(SlideLayout.TitleAndContent, presentation.SlideWidth, presentation.SlideHeight))
            tree.Add(PlaceholderShape(id++, ph, master: true));
        foreach (var shape in FooterShapes(presentation, null, 0)) tree.Add(FooterXml(id++, shape));
        var own = presentation.Master.Clone();
        foreach (var element in own.AllElements()) element.Id = id++;
        foreach (var element in own.Elements.Where(e => e is not MediaElement)) tree.Add(ElementXml(element, context));

        XElement Level(int lvl, double size, bool bullet) => new(A + $"lvl{lvl}pPr",
            new XAttribute("marL", Ns.I(bullet ? 285750L * lvl : 0)), new XAttribute("indent", bullet ? "-285750" : "0"), new XAttribute("algn", "l"),
            new XElement(A + "lnSpc", new XElement(A + "spcPct", new XAttribute("val", "100000"))),
            new XElement(A + "spcBef", new XElement(A + "spcPts", new XAttribute("val", "600"))),
            bullet ? new XElement(A + "buFont", new XAttribute("typeface", "Arial")) : null,
            bullet ? new XElement(A + "buChar", new XAttribute("char", "•")) : new XElement(A + "buNone"),
            new XElement(A + "defRPr", new XAttribute("sz", Ns.I((long)(size * 100))), Ns.Solid("tx1"), new XElement(A + "latin", new XAttribute("typeface", "+mn-lt"))));

        var txStyles = new XElement(P + "txStyles",
            new XElement(P + "titleStyle", new XElement(A + "lvl1pPr", new XAttribute("algn", "l"),
                new XElement(A + "lnSpc", new XElement(A + "spcPct", new XAttribute("val", "90000"))),
                new XElement(A + "spcBef", new XElement(A + "spcPct", new XAttribute("val", "0"))),
                new XElement(A + "buNone"),
                new XElement(A + "defRPr", new XAttribute("sz", "4000"), Ns.Solid("tx1"), new XElement(A + "latin", new XAttribute("typeface", "+mj-lt"))))),
            new XElement(P + "bodyStyle", Enumerable.Range(1, 5).Select(l => Level(l, TextDefaults.Size(PlaceholderRole.Body, l - 1), true))),
            new XElement(P + "otherStyle", new XElement(A + "lvl1pPr", new XAttribute("algn", "l"),
                new XElement(A + "defRPr", new XAttribute("sz", "1800"), Ns.Solid("tx1"), new XElement(A + "latin", new XAttribute("typeface", "+mn-lt"))))));

        return Ns.Root(P + "sldMaster",
            new XElement(P + "cSld", Background(t.BackgroundTo is null ? "bg1" : t.Background, t.BackgroundTo), tree),
            ClrMap(t),
            new XElement(P + "sldLayoutIdLst", layoutIds),
            txStyles);
    }

    private static XElement LayoutXml(Presentation presentation, SlideLayout layout, string name)
    {
        var tree = new XElement(P + "spTree", GroupProps(), EmptyGroupShapeProps());
        var id = 2;
        foreach (var ph in SlideFactory.Placeholders(layout, presentation.SlideWidth, presentation.SlideHeight))
            tree.Add(PlaceholderShape(id++, ph, master: false));
        foreach (var shape in FooterShapes(presentation, null, 0)) tree.Add(FooterXml(id++, shape));
        return Ns.Root(P + "sldLayout", new XAttribute("type", Ns.LayoutType(layout)), new XAttribute("preserve", "1"),
            new XElement(P + "cSld", new XAttribute("name", name), tree),
            new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));
    }

    private static XElement NotesMasterXml(SlideTheme t)
    {
        var tree = new XElement(P + "spTree", GroupProps(), EmptyGroupShapeProps(),
            NotesPlaceholder(2, "Imagen de diapositiva", "sldImg", null, 381000, 685800, 6096000, 3429000, null),
            NotesPlaceholder(3, "Notas", "body", 1, 685800, 4400550, 5486400, 3600450, "Haga clic para modificar las notas"));
        return Ns.Root(P + "notesMaster",
            new XElement(P + "cSld", new XElement(P + "bg", new XElement(P + "bgRef", new XAttribute("idx", "1001"), Ns.Color("bg1"))), tree),
            ClrMap(t with { IsDark = false }),
            new XElement(P + "notesStyle", new XElement(A + "lvl1pPr", new XAttribute("marL", "0"), new XAttribute("algn", "l"),
                new XElement(A + "defRPr", new XAttribute("sz", "1200"), Ns.Solid("tx1"), new XElement(A + "latin", new XAttribute("typeface", "+mn-lt"))))));
    }

    private static XElement NotesPlaceholder(int id, string name, string type, int? idx, long x, long y, long cx, long cy, string? text)
    {
        var ph = new XElement(P + "ph", new XAttribute("type", type));
        if (idx is not null) ph.Add(new XAttribute("idx", idx));
        var sp = new XElement(P + "sp",
            new XElement(P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)),
                new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", "1"), type == "sldImg" ? new XAttribute("noRot", "1") : null,
                    type == "sldImg" ? new XAttribute("noChangeAspect", "1") : null)),
                new XElement(P + "nvPr", ph)),
            new XElement(P + "spPr",
                new XElement(A + "xfrm", new XElement(A + "off", new XAttribute("x", Ns.I(x)), new XAttribute("y", Ns.I(y))),
                    new XElement(A + "ext", new XAttribute("cx", Ns.I(cx)), new XAttribute("cy", Ns.I(cy)))),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
        if (text is not null)
            sp.Add(new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", "es-DO")), new XElement(A + "t", text)))));
        return sp;
    }

    private static XElement NotesSlideXml(string notes)
    {
        var body = new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"));
        foreach (var line in notes.Replace("\r\n", "\n").Split('\n'))
        {
            var p = new XElement(A + "p");
            if (line.Length > 0) p.Add(new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", "es-DO"), new XAttribute("dirty", "0")), new XElement(A + "t", line)));
            p.Add(new XElement(A + "endParaRPr", new XAttribute("lang", "es-DO"), new XAttribute("dirty", "0")));
            body.Add(p);
        }
        var tree = new XElement(P + "spTree", GroupProps(), EmptyGroupShapeProps(),
            new XElement(P + "sp",
                new XElement(P + "nvSpPr",
                    new XElement(P + "cNvPr", new XAttribute("id", "2"), new XAttribute("name", "Imagen de diapositiva")),
                    new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", "1"), new XAttribute("noRot", "1"), new XAttribute("noChangeAspect", "1"))),
                    new XElement(P + "nvPr", new XElement(P + "ph", new XAttribute("type", "sldImg")))),
                new XElement(P + "spPr")),
            new XElement(P + "sp",
                new XElement(P + "nvSpPr",
                    new XElement(P + "cNvPr", new XAttribute("id", "3"), new XAttribute("name", "Notas")),
                    new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", "1"))),
                    new XElement(P + "nvPr", new XElement(P + "ph", new XAttribute("type", "body"), new XAttribute("idx", "1")))),
                new XElement(P + "spPr"),
                body));
        return Ns.Root(P + "notes", new XElement(P + "cSld", tree), new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));
    }

    // ─────────────────────────────── Diapositivas ───────────────────────────────

    private static XElement SlideXml(Slide slide, SlideWriteContext context)
    {
        var tree = new XElement(P + "spTree", GroupProps(), EmptyGroupShapeProps());
        foreach (var element in slide.Elements) tree.Add(ElementXml(element, context));
        var id = slide.AllElements().Select(e => e.Id).DefaultIfEmpty(1).Max() + 1;
        foreach (var shape in FooterShapes(context.Presentation, slide, context.Presentation.Slides.IndexOf(slide) + 1)) tree.Add(FooterXml(id++, shape));

        var cSld = new XElement(P + "cSld");
        if (slide.Background is not null) cSld.Add(Background(slide.Background, null));
        cSld.Add(tree);

        var root = Ns.Root(P + "sld", cSld, new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));
        root.Add(new XAttribute(XNamespace.Xmlns + "p14", Ns.P14.NamespaceName));
        if (slide.Hidden) root.Add(new XAttribute("show", "0"));
        if (slide.HideMasterShapes) root.Add(new XAttribute("showMasterSp", "0"));
        if (TransitionXml(slide.Transition) is { } transition) root.Add(transition);
        if (AnimationXml.Build(slide) is { } timing) root.Add(timing);
        return root;
    }

    private static XElement ElementXml(SlideElement element, SlideWriteContext context) => element switch
    {
        ShapeElement s => ShapeXml(s, context),
        PictureElement p => PictureXml(p, context),
        TableElement t => TableXml(t, context),
        ChartElement c => ChartXml(c, context),
        MediaElement m => MediaXml(m, context),
        GroupElement g => GroupXml(g, context),
        _ => throw new NotSupportedException(element.GetType().Name),
    };

    private static XElement ShapeXml(ShapeElement s, SlideWriteContext context)
    {
        var nvPr = new XElement(P + "nvPr");
        if (s.IsPlaceholder) nvPr.Add(PlaceholderTag(s.Role, s.PlaceholderIndex));
        var cNvSpPr = new XElement(P + "cNvSpPr");
        if (s.IsPlaceholder) cNvSpPr.Add(new XElement(A + "spLocks", new XAttribute("noGrp", "1")));
        else if (s.Fill is null && s.LineColor is null && s.Geometry == ShapeGeometry.Rectangle) cNvSpPr.Add(new XAttribute("txBox", "1"));

        var spPr = new XElement(P + "spPr", Ns.Xfrm(A, s.X, s.Y, s.Width, s.Height, s.Rotation, s.FlipH, s.FlipV),
            new XElement(A + "prstGeom", new XAttribute("prst", Ns.Preset(s.Geometry)), new XElement(A + "avLst")));
        spPr.Add(s.Fill is null ? new XElement(A + "noFill") : Ns.Solid(s.Fill));
        if (s.LineColor is null) spPr.Add(new XElement(A + "ln", new XElement(A + "noFill")));
        else
        {
            var ln = new XElement(A + "ln", new XAttribute("w", Ns.I(Ns.Emu(s.LineWidth))), Ns.Solid(s.LineColor));
            if (s.Geometry == ShapeGeometry.Arrow) ln.Add(new XElement(A + "tailEnd", new XAttribute("type", "triangle")));
            spPr.Add(ln);
        }

        var sp = new XElement(P + "sp",
            new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", s.Id), new XAttribute("name", NameOf(s))), cNvSpPr, nvPr),
            spPr);
        if (!s.IsLine) sp.Add(TextBodyXml(P + "txBody", s.Text, s.Role, s.Fill is not null && !s.IsPlaceholder ? "lt1" : null));
        return sp;
    }

    private static string NameOf(SlideElement e) => e.Name.Length > 0 ? e.Name : $"{e.GetType().Name.Replace("Element", "")} {e.Id}";

    private static string Align(TextAlign a) => a switch { TextAlign.Center => "ctr", TextAlign.Right => "r", TextAlign.Justify => "just", _ => "l" };

    private static string Anchor(VerticalAnchor a) => a switch { VerticalAnchor.Middle => "ctr", VerticalAnchor.Bottom => "b", _ => "t" };

    /// <summary>Texto con formato. <paramref name="defaultColor"/> se escribe cuando el texto no tiene color propio.</summary>
    internal static XElement TextBodyXml(XName name, TextBody body, PlaceholderRole role, string? defaultColor)
    {
        var bodyPr = new XElement(A + "bodyPr", new XAttribute("wrap", body.Wrap ? "square" : "none"),
            new XAttribute("lIns", Ns.I(Ns.Emu(body.InsetLeft))), new XAttribute("tIns", Ns.I(Ns.Emu(body.InsetTop))),
            new XAttribute("rIns", Ns.I(Ns.Emu(body.InsetRight))), new XAttribute("bIns", Ns.I(Ns.Emu(body.InsetBottom))),
            new XAttribute("rtlCol", "0"), new XAttribute("anchor", Anchor(body.Anchor)));
        bodyPr.Add(role == PlaceholderRole.None ? new XElement(A + "noAutofit") : new XElement(A + "normAutofit"));
        var element = new XElement(name, bodyPr, new XElement(A + "lstStyle"));
        var paragraphs = body.Paragraphs.Count > 0 ? body.Paragraphs : new List<TextParagraph> { new() };
        var number = 0;
        foreach (var p in paragraphs)
        {
            number = p.Bullet == BulletKind.Number ? number + 1 : 0;
            var size = TextDefaults.Size(role, p.Level);
            var indent = p.Bullet == BulletKind.None ? 0 : 285750L;
            var pPr = new XElement(A + "pPr",
                new XAttribute("marL", Ns.I(p.Bullet == BulletKind.None ? 285750L * p.Level : indent * (p.Level + 1))),
                new XAttribute("indent", Ns.I(-indent)), new XAttribute("algn", Align(p.Align)));
            if (p.Level > 0) pPr.Add(new XAttribute("lvl", p.Level));
            pPr.Add(new XElement(A + "lnSpc", new XElement(A + "spcPct", new XAttribute("val", Ns.I((long)Math.Round(p.LineSpacing * 100000))))),
                new XElement(A + "spcBef", new XElement(A + "spcPts", new XAttribute("val", Ns.I((long)Math.Round(p.SpaceBefore * 100))))));
            switch (p.Bullet)
            {
                case BulletKind.Bullet:
                    pPr.Add(new XElement(A + "buFont", new XAttribute("typeface", "Arial")), new XElement(A + "buChar", new XAttribute("char", "•")));
                    break;
                case BulletKind.Number:
                    pPr.Add(new XElement(A + "buFont", new XAttribute("typeface", "+mj-lt")), new XElement(A + "buAutoNum", new XAttribute("type", "arabicPeriod")));
                    break;
                default:
                    pPr.Add(new XElement(A + "buNone"));
                    break;
            }
            var para = new XElement(A + "p", pPr);
            foreach (var run in p.Runs)
            {
                var pieces = run.Text.Split('\v');
                for (var i = 0; i < pieces.Length; i++)
                {
                    if (i > 0) para.Add(new XElement(A + "br", RunProps(A + "rPr", run, size, defaultColor)));
                    if (pieces[i].Length > 0) para.Add(new XElement(A + "r", RunProps(A + "rPr", run, size, defaultColor), new XElement(A + "t", pieces[i])));
                }
            }
            var last = p.Runs.LastOrDefault() ?? new TextRun();
            para.Add(RunProps(A + "endParaRPr", last, size, defaultColor));
            element.Add(para);
        }
        return element;
    }

    private static XElement RunProps(XName name, TextRun run, double defaultSize, string? defaultColor)
    {
        var rPr = new XElement(name, new XAttribute("lang", "es-DO"), new XAttribute("sz", Ns.I((long)Math.Round((run.Size ?? defaultSize) * 100))));
        if (run.Bold) rPr.Add(new XAttribute("b", "1"));
        if (run.Italic) rPr.Add(new XAttribute("i", "1"));
        if (run.Underline) rPr.Add(new XAttribute("u", "sng"));
        if (run.Strike) rPr.Add(new XAttribute("strike", "sngStrike"));
        rPr.Add(new XAttribute("dirty", "0"));
        if ((run.Color ?? defaultColor) is { } color) rPr.Add(Ns.Solid(color));
        if (run.Font is not null) rPr.Add(new XElement(A + "latin", new XAttribute("typeface", run.Font)));
        return rPr;
    }

    private static XElement PictureXml(PictureElement p, SlideWriteContext context)
    {
        var id = context.ImageId(p.Data, p.ContentType);
        var cNvPr = new XElement(P + "cNvPr", new XAttribute("id", p.Id), new XAttribute("name", NameOf(p)));
        if (!string.IsNullOrEmpty(p.Description)) cNvPr.Add(new XAttribute("descr", p.Description));
        return new XElement(P + "pic",
            new XElement(P + "nvPicPr", cNvPr, new XElement(P + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", "1"))), new XElement(P + "nvPr")),
            new XElement(P + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", id)), new XElement(A + "stretch", new XElement(A + "fillRect"))),
            new XElement(P + "spPr", Ns.Xfrm(A, p.X, p.Y, p.Width, p.Height, p.Rotation, p.FlipH, p.FlipV),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
    }

    private static XElement GraphicFrame(SlideElement e, XElement graphicData) => new(P + "graphicFrame",
        new XElement(P + "nvGraphicFramePr",
            new XElement(P + "cNvPr", new XAttribute("id", e.Id), new XAttribute("name", NameOf(e))),
            new XElement(P + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noGrp", "1"))),
            new XElement(P + "nvPr")),
        Ns.Xfrm(P, e.X, e.Y, e.Width, e.Height),
        new XElement(A + "graphic", graphicData));

    private static XElement TableXml(TableElement t, SlideWriteContext context)
    {
        var tbl = new XElement(A + "tbl",
            new XElement(A + "tblPr", new XAttribute("firstRow", t.HeaderRow ? "1" : "0"), new XAttribute("bandRow", t.BandedRows ? "1" : "0")),
            new XElement(A + "tblGrid", t.ColumnWidths.Select(w => new XElement(A + "gridCol", new XAttribute("w", Ns.I(Ns.Emu(w)))))));
        var border = context.Theme.IsDark ? "bg2" : "bg1";
        XElement Line(string side) => new(A + side, new XAttribute("w", "12700"), Ns.Solid(border));
        for (var r = 0; r < t.RowCount; r++)
        {
            var tr = new XElement(A + "tr", new XAttribute("h", Ns.I(Ns.Emu(t.RowHeights[r]))));
            for (var c = 0; c < t.ColumnCount; c++)
            {
                var cell = t.Rows[r][c];
                var textColor = TableStyle.CellTextColor(t, r);
                var body = cell.Text;
                if (t.HeaderRow && r == 0)
                {
                    body = body.Clone();
                    foreach (var run in body.AllRuns) run.Bold = true;
                }
                tr.Add(new XElement(A + "tc",
                    TextBodyXml(A + "txBody", body, PlaceholderRole.None, textColor),
                    new XElement(A + "tcPr", new XAttribute("marL", "91440"), new XAttribute("marR", "91440"), new XAttribute("marT", "45720"),
                        new XAttribute("marB", "45720"), new XAttribute("anchor", Anchor(cell.Text.Anchor)),
                        Line("lnL"), Line("lnR"), Line("lnT"), Line("lnB"),
                        Ns.Solid(TableStyle.CellFill(t, context.Theme, r, c)))));
            }
            tbl.Add(tr);
        }
        return GraphicFrame(t, new XElement(A + "graphicData", new XAttribute("uri", Ns.TableUri), tbl));
    }

    private static XElement ChartXml(ChartElement chart, SlideWriteContext context)
    {
        var part = context.Part.AddNewPart<ChartPart>();
        var (wb, sheet, model) = chart.ToWorksheet();
        var space = Calc.Engine.IO.ChartXml.Build(sheet, model);
        var embedded = part.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
        using (var s = new MemoryStream(XlsxWriter.ToBytes(wb))) embedded.FeedData(s);
        space.Append(new C.ExternalData(new C.AutoUpdate { Val = false }) { Id = part.GetIdOfPart(embedded) });
        part.ChartSpace = space;
        var id = context.Part.GetIdOfPart(part);
        var graphicData = new XElement(A + "graphicData", new XAttribute("uri", Ns.ChartUri),
            new XElement(Ns.C + "chart", new XAttribute(XNamespace.Xmlns + "c", Ns.C.NamespaceName), new XAttribute(R + "id", id)));
        return GraphicFrame(chart, graphicData);
    }

    private static XElement MediaXml(MediaElement m, SlideWriteContext context)
    {
        var media = context.Doc.CreateMediaDataPart(m.ContentType, m.Extension);
        using (var s = new MemoryStream(m.Data)) media.FeedData(s);
        string linkId = m.Kind == MediaKind.Video
            ? ((SlidePart)context.Part).AddVideoReferenceRelationship(media).Id
            : ((SlidePart)context.Part).AddAudioReferenceRelationship(media).Id;
        var embedId = ((SlidePart)context.Part).AddMediaReferenceRelationship(media).Id;
        var poster = m.Poster.Length > 0 ? m.Poster : TinyPng;
        var imageId = context.ImageId(poster, m.Poster.Length > 0 ? m.PosterContentType : "image/png");

        var file = new XElement(A + (m.Kind == MediaKind.Video ? "videoFile" : "audioFile"), new XAttribute(R + "link", linkId));
        var nvPr = new XElement(P + "nvPr", file,
            new XElement(P + "extLst", new XElement(P + "ext", new XAttribute("uri", Ns.MediaExtUri),
                new XElement(Ns.P14 + "media", new XAttribute(XNamespace.Xmlns + "p14", Ns.P14.NamespaceName), new XAttribute(R + "embed", embedId)))));
        return new XElement(P + "pic",
            new XElement(P + "nvPicPr",
                new XElement(P + "cNvPr", new XAttribute("id", m.Id), new XAttribute("name", m.FileName)),
                new XElement(P + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", "1"))),
                nvPr),
            new XElement(P + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", imageId)), new XElement(A + "stretch", new XElement(A + "fillRect"))),
            new XElement(P + "spPr", Ns.Xfrm(A, m.X, m.Y, m.Width, m.Height, m.Rotation),
                new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
    }

    /// <summary>PNG de 1×1 gris para medios sin portada.</summary>
    internal static readonly byte[] TinyPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkaGj4DwAFhAKAjM1mJgAAAABJRU5ErkJggg==");

    private static XElement GroupXml(GroupElement g, SlideWriteContext context)
    {
        g.FitToChildren();
        var group = new XElement(P + "grpSp",
            new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", g.Id), new XAttribute("name", NameOf(g))),
                new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
            new XElement(P + "grpSpPr", Ns.Xfrm(A, g.X, g.Y, g.Width, g.Height, g.Rotation, group: true)));
        foreach (var child in g.Children) group.Add(ElementXml(child, context));
        return group;
    }

    // ─────────────────────────────── Transiciones ───────────────────────────────

    private static XElement? TransitionXml(SlideTransition t)
    {
        if (t.Kind == TransitionKind.None && t.AdvanceAfterMs is null && t.AdvanceOnClick) return null;
        var transition = new XElement(P + "transition",
            new XAttribute("spd", t.DurationMs <= 500 ? "fast" : t.DurationMs <= 800 ? "med" : "slow"));
        if (!t.AdvanceOnClick) transition.Add(new XAttribute("advClick", "0"));
        if (t.AdvanceAfterMs is { } after) transition.Add(new XAttribute("advTm", Ns.I((long)after)));
        var dir = t.Direction switch { TransitionDirection.Right => "r", TransitionDirection.Up => "u", TransitionDirection.Down => "d", _ => "l" };
        switch (t.Kind)
        {
            case TransitionKind.Fade: transition.Add(new XElement(P + "fade")); break;
            case TransitionKind.Push: transition.Add(new XElement(P + "push", new XAttribute("dir", dir))); break;
            case TransitionKind.Wipe: transition.Add(new XElement(P + "wipe", new XAttribute("dir", dir))); break;
            case TransitionKind.Split:
                transition.Add(new XElement(P + "split", new XAttribute("orient", t.Direction is TransitionDirection.Up or TransitionDirection.Down ? "horz" : "vert"), new XAttribute("dir", "out")));
                break;
            case TransitionKind.Cover: transition.Add(new XElement(P + "cover", new XAttribute("dir", dir))); break;
            case TransitionKind.Zoom: transition.Add(new XElement(P + "zoom", new XAttribute("dir", "in"))); break;
        }
        return transition;
    }
}
