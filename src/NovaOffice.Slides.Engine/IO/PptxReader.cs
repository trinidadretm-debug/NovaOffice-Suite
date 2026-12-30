using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Calc.Engine;

namespace NovaOffice.Slides.Engine.IO;

/// <summary>
/// Abre archivos .pptx/.potx (de NovaSlides o de PowerPoint): tema, diapositivas con herencia de los
/// marcadores del diseño y del patrón, formas, texto, imágenes, tablas, gráficos, video/audio, grupos,
/// notas, transiciones y animaciones de entrada. Lo que no se reconoce se omite sin impedir la apertura.
/// </summary>
public static class PptxReader
{
    private static readonly XNamespace P = Ns.P, A = Ns.A, R = Ns.R, C = Ns.C;
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static Presentation Read(byte[] bytes)
    {
        using var ms = new MemoryStream(bytes, writable: false);
        return Read(ms);
    }

    public static Presentation Read(Stream stream)
    {
        try
        {
            return ReadCore(stream);
        }
        catch (Exception ex) when (ex is not (InvalidDataException or OutOfMemoryException))
        {
            // Paquete ilegible, XML mal formado, partes que faltan…
            throw new InvalidDataException("El archivo no es una presentación válida o está dañado.", ex);
        }
    }

    private static Presentation ReadCore(Stream stream)
    {
        using var doc = PresentationDocument.Open(stream, false);
        var presPart = doc.PresentationPart ?? throw new InvalidDataException("El archivo no contiene una presentación.");
        var presXml = Load(presPart);
        var result = new Presentation();
        var size = presXml.Element(P + "sldSz");
        if (size is not null)
        {
            result.SlideWidth = Math.Max(72, Ns.Pt((string?)size.Attribute("cx")));
            result.SlideHeight = Math.Max(72, Ns.Pt((string?)size.Attribute("cy")));
        }

        var firstMaster = presPart.SlideMasterParts.FirstOrDefault();
        if (firstMaster is not null)
        {
            result.Theme = ReadTheme(firstMaster, result.SlideWidth, result.SlideHeight);
            ReadMaster(firstMaster, result);
        }
        try
        {
            result.Title = doc.PackageProperties.Title ?? "";
            result.Author = doc.PackageProperties.Creator ?? "";
        }
        catch (InvalidOperationException)
        {
            // Propiedades del paquete ilegibles: no impiden abrir la presentación.
        }

        var slideIds = presXml.Element(P + "sldIdLst")?.Elements(P + "sldId") ?? Enumerable.Empty<XElement>();
        foreach (var sldId in slideIds)
        {
            var rid = (string?)sldId.Attribute(R + "id");
            if (rid is null || presPart.GetPartById(rid) is not SlidePart slidePart) continue;
            try
            {
                result.Slides.Add(ReadSlide(slidePart, result));
            }
            catch (Exception ex) when (ex is FormatException or InvalidOperationException or ArgumentException or KeyNotFoundException)
            {
                // Una diapositiva dañada no impide abrir las demás: se conserva una vacía en su lugar.
                result.Slides.Add(new Slide { Layout = SlideLayout.Blank, Notes = "No se pudo leer esta diapositiva: " + ex.Message });
            }
        }
        if (result.Slides.Count == 0) result.Slides.Add(SlideFactory.Create(result, SlideLayout.Title));
        result.Footer = ReadFooter(presPart, result);
        return result;
    }

    /// <summary>Dibujos y textos fijos del patrón (los marcadores y el adorno del tema se generan aparte).</summary>
    private static void ReadMaster(SlideMasterPart part, Presentation presentation)
    {
        try
        {
            var xml = Load(part);
            var ctx = new SlideContext { Part = part, Theme = presentation.Theme, Layout = null, Master = xml };
            if (xml.Element(P + "cSld")?.Element(P + "spTree") is not { } tree) return;
            foreach (var child in ShapeChildren(tree))
            {
                if (child.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph") is not null || child.Element(P + "nvPicPr")?.Element(P + "nvPr")?.Element(P + "ph") is not null) continue;
                if (ReadElement(child, ctx, null) is { } element && !IsDecoration(element) && element is not MediaElement) presentation.Master.Elements.Add(element);
            }
            presentation.Master.EnsureIds();
        }
        catch (Exception ex) when (ex is FormatException or InvalidOperationException or ArgumentException or KeyNotFoundException)
        {
            // Un patrón dañado no impide abrir las diapositivas.
        }
    }

    private static bool IsDecoration(SlideElement e) => e.Name == PptxWriter.DecorationName;

    /// <summary>El pie es el mismo en toda la presentación: se toma de las diapositivas que lo llevan.</summary>
    private static SlideFooter ReadFooter(PresentationPart presentationPart, Presentation presentation)
    {
        string? text = null;
        bool number = false, onTitle = false;
        foreach (var part in presentationPart.SlideParts)
        {
            var found = false;
            foreach (var ph in Load(part).Descendants(P + "ph"))
            {
                var type = (string?)ph.Attribute("type");
                if (type == "sldNum") number = found = true;
                if (type != "ftr" || ph.Ancestors(P + "sp").FirstOrDefault() is not { } sp) continue;
                var value = string.Concat(sp.Descendants(A + "t").Select(t => t.Value));
                if (value.Length == 0) continue;
                text ??= value;
                found = true;
            }
            if (found && part.SlideLayoutPart is { } layout && (string?)Load(layout).Attribute("type") == "title") onTitle = true;
        }
        if (text is null && !number) return SlideFooter.None;
        return new SlideFooter(text ?? "", number, !onTitle && presentation.Slides.Any(s => s.Layout == SlideLayout.Title));
    }

    private static XElement Load(OpenXmlPart part)
    {
        using var s = part.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(s).Root ?? new XElement("empty");
    }

    // ─────────────────────────────── Tema ───────────────────────────────

    private static SlideTheme ReadTheme(SlideMasterPart master, double width, double height)
    {
        var masterXml = Load(master);
        var isDark = (string?)masterXml.Element(P + "clrMap")?.Attribute("bg1") == "dk1";
        var theme = new SlideTheme { IsDark = isDark, Decoration = ThemeDecoration.None };
        if (master.ThemePart is { } themePart)
        {
            var t = Load(themePart);
            var scheme = t.Descendants(A + "clrScheme").FirstOrDefault();
            string Clr(string name, string fallback)
            {
                var e = scheme?.Element(A + name)?.Elements().FirstOrDefault();
                return e?.Name.LocalName switch
                {
                    "srgbClr" => "#" + ((string?)e.Attribute("val") ?? "000000").ToUpperInvariant(),
                    "sysClr" => "#" + ((string?)e.Attribute("lastClr") ?? (name.StartsWith("dk") ? "000000" : "FFFFFF")).ToUpperInvariant(),
                    _ => fallback,
                };
            }
            var font = t.Descendants(A + "fontScheme").FirstOrDefault();
            string Font(string kind, string fallback) => (string?)font?.Element(A + kind)?.Element(A + "latin")?.Attribute("typeface") is { Length: > 0 } f ? f : fallback;
            theme = theme with
            {
                Name = (string?)t.Attribute("name") is { Length: > 0 } n ? n : "Tema personalizado",
                Dark1 = Clr("dk1", "#000000"), Light1 = Clr("lt1", "#FFFFFF"), Dark2 = Clr("dk2", "#44546A"), Light2 = Clr("lt2", "#E7E6E6"),
                Accents = Enumerable.Range(1, 6).Select(i => Clr("accent" + i, SlideThemes.Simple.Accents[i - 1])).ToArray(),
                MajorFont = Font("majorFont", "Calibri Light"),
                MinorFont = Font("minorFont", "Calibri"),
            };
        }

        var grad = masterXml.Element(P + "cSld")?.Element(P + "bg")?.Descendants(A + "gradFill").FirstOrDefault();
        if (grad is not null)
        {
            var stops = grad.Descendants(A + "gs").Select(g => ResolveColor(g.Elements().FirstOrDefault(), theme)).Where(c => c is not null).ToList();
            if (stops.Count >= 2) theme = theme with { BackgroundTo = theme.Resolve(stops[^1]) };
        }

        // El adorno se reconoce por sus formas (llevan un nombre propio) comparándolas con las de cada tipo.
        var decoration = masterXml.Descendants(P + "sp").Where(s => (string?)s.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("name") == PptxWriter.DecorationName)
            .Select(s => XfrmOf(s.Element(P + "spPr")?.Element(A + "xfrm"))).FirstOrDefault();
        if (decoration is { } d)
            theme = theme with
            {
                Decoration = Enum.GetValues<ThemeDecoration>().FirstOrDefault(kind => PptxWriter.DecorationShapes(theme with { Decoration = kind }, width, height).FirstOrDefault() is { } first
                    && Math.Abs(first.X - d.X) < 1 && Math.Abs(first.Y - d.Y) < 1 && Math.Abs(first.Width - d.W) < 1 && Math.Abs(first.Height - d.H) < 1),
            };
        return SlideThemes.Match(theme) ?? theme;
    }

    // ─────────────────────────────── Colores ───────────────────────────────

    /// <summary>Convierte un elemento de color DrawingML a "#RRGGBB" o a un color del tema.</summary>
    private static string? ResolveColor(XElement? e, SlideTheme theme)
    {
        if (e is null) return null;
        string? baseColor = e.Name.LocalName switch
        {
            "srgbClr" => "#" + ((string?)e.Attribute("val") ?? "000000").ToUpperInvariant(),
            "schemeClr" => (string?)e.Attribute("val") switch
            {
                "phClr" or null => null,
                "dk1" or "lt1" or "dk2" or "lt2" or "bg1" or "tx1" or "bg2" or "tx2" or "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6" => (string)e.Attribute("val")!,
                _ => "accent1",
            },
            "sysClr" => "#" + ((string?)e.Attribute("lastClr") ?? "000000").ToUpperInvariant(),
            "prstClr" => (string?)e.Attribute("val") switch
            {
                "white" => "#FFFFFF", "black" => "#000000", "red" => "#FF0000", "blue" => "#0000FF", "green" => "#008000",
                "yellow" => "#FFFF00", "gray" or "grey" => "#808080", _ => "#000000",
            },
            "scrgbClr" => ColorMath.ToHex(Pct(e, "r") * 2.55, Pct(e, "g") * 2.55, Pct(e, "b") * 2.55),
            _ => null,
        };
        if (baseColor is null) return null;
        double? lumMod = null, lumOff = null, tint = null, shade = null;
        foreach (var m in e.Elements())
        {
            var v = (double?)ParseInt((string?)m.Attribute("val")) / 1000;
            switch (m.Name.LocalName)
            {
                case "lumMod": lumMod = v; break;
                case "lumOff": lumOff = v; break;
                case "tint": tint = v; break;
                case "shade": shade = v; break;
            }
        }
        if (lumMod is null && lumOff is null && tint is null && shade is null) return baseColor;

        // Tono claro escrito por NovaSlides (lumMod = N, lumOff = 100 - N): se conserva como "accent1/N".
        if (!baseColor.StartsWith('#') && lumMod is { } lm && lumOff is { } lo && Math.Abs(lm + lo - 100) < 0.01 && tint is null && shade is null)
            return $"{baseColor}/{(int)Math.Round(lm)}";

        var hex = theme.Resolve(baseColor);
        if (tint is { } t) hex = ColorMath.Tint(hex, t / 100);
        if (shade is { } s) hex = ColorMath.Shade(hex, s / 100);
        if (lumMod is not null || lumOff is not null) hex = ColorMath.LumModOff(hex, lumMod ?? 100, lumOff ?? 0);
        return hex;
    }

    private static double Pct(XElement e, string attr) => (ParseInt((string?)e.Attribute(attr)) ?? 0) / 1000.0;

    private static long? ParseInt(string? s) => long.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : null;

    private static string? FillOf(XElement? props, SlideTheme theme, out bool explicitNone)
    {
        explicitNone = false;
        if (props is null) return null;
        foreach (var e in props.Elements())
        {
            switch (e.Name.LocalName)
            {
                case "noFill": explicitNone = true; return null;
                case "solidFill": return ResolveColor(e.Elements().FirstOrDefault(), theme);
                case "gradFill":
                    return ResolveColor(e.Descendants(A + "gs").FirstOrDefault()?.Elements().FirstOrDefault(), theme);
                case "pattFill": return ResolveColor(e.Element(A + "fgClr")?.Elements().FirstOrDefault(), theme);
                case "blipFill": return "bg2";
            }
        }
        return null;
    }

    // ─────────────────────────────── Diapositivas ───────────────────────────────

    private sealed class SlideContext
    {
        public required OpenXmlPart Part { get; init; }
        public required SlideTheme Theme { get; init; }
        public required XElement? Layout { get; init; }
        public required XElement? Master { get; init; }
        public int NextId { get; set; } = 1000;
    }

    private static Slide ReadSlide(SlidePart part, Presentation presentation)
    {
        var xml = Load(part);
        var layoutPart = part.SlideLayoutPart;
        var layoutXml = layoutPart is null ? null : Load(layoutPart);
        var masterXml = layoutPart?.SlideMasterPart is { } mp ? Load(mp) : null;
        var ctx = new SlideContext { Part = part, Theme = presentation.Theme, Layout = layoutXml, Master = masterXml };

        var slide = new Slide
        {
            Layout = LayoutFrom((string?)layoutXml?.Attribute("type"), layoutXml),
            Hidden = (string?)xml.Attribute("show") is "0" or "false",
            HideMasterShapes = (string?)xml.Attribute("showMasterSp") is "0" or "false" || (string?)layoutXml?.Attribute("showMasterSp") is "0" or "false",
        };
        var cSld = xml.Element(P + "cSld");
        var bg = cSld?.Element(P + "bg")?.Element(P + "bgPr");
        if (bg is not null)
        {
            var color = FillOf(bg, ctx.Theme, out _);
            if (color is not null && color != "bg1") slide.Background = color;
        }

        var tree = cSld?.Element(P + "spTree");
        if (tree is not null)
            foreach (var child in ShapeChildren(tree))
                if (ReadElement(child, ctx, null) is { } element) slide.Elements.Add(element);

        slide.Notes = ReadNotes(part);
        slide.Transition = ReadTransition(xml);
        slide.Animations = AnimationXml.Read(xml.Element(P + "timing"));
        slide.EnsureIds();
        return slide;
    }

    /// <summary>Hijos de un árbol de formas, resolviendo mc:AlternateContent (se usa la alternativa compatible).</summary>
    private static IEnumerable<XElement> ShapeChildren(XElement tree)
    {
        foreach (var e in tree.Elements())
        {
            if (e.Name == Mc + "AlternateContent")
            {
                var fallback = e.Element(Mc + "Fallback") ?? e.Element(Mc + "Choice");
                if (fallback is null) continue;
                foreach (var inner in fallback.Elements()) yield return inner;
            }
            else yield return e;
        }
    }

    private static SlideLayout LayoutFrom(string? type, XElement? layoutXml) => type switch
    {
        "title" => SlideLayout.Title,
        "obj" or "tx" or "txAndObj" or "objAndTx" or "txAndChart" or "chartAndTx" or "txAndClipArt" or "clipArtAndTx" or "tbl" or "chart" or "dgm" or "objOnly" or "txOverObj" or "objOverTx" or "vertTx" => SlideLayout.TitleAndContent,
        "secHead" => SlideLayout.SectionHeader,
        "twoTxTwoObj" => SlideLayout.Comparison,
        "twoObj" or "twoColTx" or "objAndTwoObj" or "twoObjAndObj" or "twoObjAndTx" or "txAndTwoObj" => SlideLayout.TwoContent,
        "titleOnly" => SlideLayout.TitleOnly,
        "blank" => SlideLayout.Blank,
        _ => layoutXml?.Descendants(P + "ph").Any(p => (string?)p.Attribute("type") is null or "body" or "obj") == true
            ? SlideLayout.TitleAndContent
            : layoutXml?.Descendants(P + "ph").Any() == true ? SlideLayout.TitleOnly : SlideLayout.Blank,
    };

    private static (PlaceholderRole Role, int Index)? PlaceholderOf(XElement nvPr)
    {
        var ph = nvPr.Element(P + "ph");
        if (ph is null) return null;
        var index = (int?)ph.Attribute("idx") ?? 0;
        return (string?)ph.Attribute("type") switch
        {
            "ctrTitle" => (PlaceholderRole.CenteredTitle, 0),
            "title" => (PlaceholderRole.Title, 0),
            "subTitle" => (PlaceholderRole.Subtitle, Math.Max(1, index)),
            "dt" or "ftr" or "sldNum" or "hdr" or "sldImg" => null,
            "pic" or "chart" or "tbl" or "clipArt" or "dgm" or "media" => (PlaceholderRole.Body, Math.Max(1, index)),
            _ => (PlaceholderRole.Body, Math.Max(1, index)),
        };
    }

    /// <summary>Busca en el diseño y en el patrón el marcador equivalente (para heredar posición y estilo).</summary>
    private static IEnumerable<XElement> InheritedPlaceholders(XElement sp, SlideContext ctx)
    {
        var ph = sp.Descendants(P + "ph").FirstOrDefault();
        if (ph is null) yield break;
        var type = (string?)ph.Attribute("type") ?? "obj";
        var idx = (string?)ph.Attribute("idx");
        foreach (var source in new[] { ctx.Layout, ctx.Master })
        {
            if (source is null) continue;
            var candidates = source.Descendants(P + "sp").Where(s => s.Descendants(P + "ph").Any()).ToList();
            XElement? Match(Func<XElement, bool> predicate) => candidates.FirstOrDefault(s => predicate(s.Descendants(P + "ph").First()));
            string Type(XElement p) => (string?)p.Attribute("type") ?? "obj";
            var found = idx is not null && type is not ("title" or "ctrTitle")
                ? Match(p => (string?)p.Attribute("idx") == idx) ?? Match(p => Type(p) == type)
                : Match(p => Type(p) == type);
            if (found is null && source == ctx.Master)
            {
                var masterType = type switch { "ctrTitle" => "title", "subTitle" or "obj" => "body", _ => type };
                found = Match(p => Type(p) == masterType || masterType == "body" && Type(p) == "obj");
            }
            if (found is not null) yield return found;
        }
    }

    private static (double X, double Y, double W, double H, double Rot, bool FlipH, bool FlipV)? XfrmOf(XElement? xfrm)
    {
        if (xfrm is null) return null;
        var off = xfrm.Element(A + "off");
        var ext = xfrm.Element(A + "ext");
        if (off is null || ext is null) return null;
        return (Ns.Pt((string?)off.Attribute("x")), Ns.Pt((string?)off.Attribute("y")), Ns.Pt((string?)ext.Attribute("cx")), Ns.Pt((string?)ext.Attribute("cy")),
            (ParseInt((string?)xfrm.Attribute("rot")) ?? 0) / 60000.0,
            (string?)xfrm.Attribute("flipH") is "1" or "true", (string?)xfrm.Attribute("flipV") is "1" or "true");
    }

    private static bool ApplyXfrm(SlideElement e, XElement? xfrm)
    {
        if (XfrmOf(xfrm) is not { } x) return false;
        (e.X, e.Y, e.Width, e.Height, e.Rotation, e.FlipH, e.FlipV) = x;
        return true;
    }

    private static SlideElement? ReadElement(XElement e, SlideContext ctx, Func<SlideElement, SlideElement>? map)
    {
        SlideElement? result = e.Name.LocalName switch
        {
            "sp" or "cxnSp" => ReadShape(e, ctx),
            "pic" => ReadPicture(e, ctx),
            "graphicFrame" => ReadGraphicFrame(e, ctx),
            "grpSp" => ReadGroup(e, ctx),
            _ => null,
        };
        if (result is null) return null;
        var cNvPr = e.Descendants(P + "cNvPr").FirstOrDefault();
        result.Id = (int?)cNvPr?.Attribute("id") ?? ctx.NextId++;
        result.Name = (string?)cNvPr?.Attribute("name") ?? "";
        return map is null ? result : map(result);
    }

    private static ShapeElement? ReadShape(XElement sp, SlideContext ctx)
    {
        var nvPr = sp.Descendants(P + "nvPr").FirstOrDefault();
        var placeholder = nvPr is null ? null : PlaceholderOf(nvPr);
        if (nvPr?.Element(P + "ph") is not null && placeholder is null) return null; // fecha, pie, número de diapositiva
        var inherited = placeholder is null ? new List<XElement>() : InheritedPlaceholders(sp, ctx).ToList();

        var shape = new ShapeElement();
        if (placeholder is { } ph)
        {
            shape.Role = ph.Role;
            shape.PlaceholderIndex = ph.Index;
        }
        var spPr = sp.Element(P + "spPr");
        if (!ApplyXfrm(shape, spPr?.Element(A + "xfrm")))
        {
            var fromLayout = inherited.Select(i => i.Element(P + "spPr")?.Element(A + "xfrm")).FirstOrDefault(x => x is not null);
            if (!ApplyXfrm(shape, fromLayout)) return null;
        }

        var preset = (string?)spPr?.Element(A + "prstGeom")?.Attribute("prst");
        shape.Geometry = Ns.Geometry(preset);
        var style = sp.Element(P + "style");
        var fill = FillOf(spPr, ctx.Theme, out var noFill);
        if (fill is null && !noFill && style is not null && sp.Name.LocalName == "sp")
            fill = ResolveColor(style.Element(A + "fillRef")?.Elements().FirstOrDefault(), ctx.Theme);
        shape.Fill = shape.IsLine ? null : fill;

        var ln = spPr?.Element(A + "ln");
        var lineColor = ln is null ? null : FillOf(ln, ctx.Theme, out _);
        var lineNone = ln?.Element(A + "noFill") is not null;
        if (lineColor is null && !lineNone && style is not null)
            lineColor = ResolveColor(style.Element(A + "lnRef")?.Elements().FirstOrDefault(), ctx.Theme);
        shape.LineColor = lineNone ? null : lineColor;
        if (ParseInt((string?)ln?.Attribute("w")) is { } w) shape.LineWidth = w / Ns.EmuPerPoint;
        else if (shape.LineColor is not null) shape.LineWidth = 0.75;
        if (shape.Geometry == ShapeGeometry.Line && (ln?.Element(A + "tailEnd") is { } tail && (string?)tail.Attribute("type") is not (null or "none")
                                                      || ln?.Element(A + "headEnd") is { } head && (string?)head.Attribute("type") is not (null or "none")))
            shape.Geometry = ShapeGeometry.Arrow;
        if (sp.Name.LocalName == "cxnSp" && shape.Geometry != ShapeGeometry.Arrow) shape.Geometry = ShapeGeometry.Line;
        if (shape.IsLine && shape.LineColor is null) shape.LineColor = "tx1";

        var txBody = sp.Element(P + "txBody");
        var defaultColor = shape.Fill is not null && !shape.IsPlaceholder ? "lt1" : "tx1";
        var fontRefColor = style?.Element(A + "fontRef")?.Elements().FirstOrDefault() is { } fr ? ResolveColor(fr, ctx.Theme) : null;
        var chain = StyleChain(sp, inherited, shape.Role, ctx);
        shape.Text = txBody is null
            ? new TextBody { Paragraphs = { TextParagraph.Of("", shape.Fill is not null ? TextAlign.Center : TextAlign.Left) }, Anchor = shape.Fill is not null ? VerticalAnchor.Middle : VerticalAnchor.Top }
            : ReadTextBody(txBody, chain, inherited, shape.Role, ctx.Theme, fontRefColor ?? defaultColor, defaultColor);
        return shape;
    }

    /// <summary>Estilos de lista de los que hereda el texto: propio, diseño, patrón y estilos de texto del patrón.</summary>
    private static List<XElement> StyleChain(XElement sp, List<XElement> inherited, PlaceholderRole role, SlideContext ctx)
    {
        var chain = new List<XElement>();
        if (sp.Element(P + "txBody")?.Element(A + "lstStyle") is { } own) chain.Add(own);
        foreach (var i in inherited)
            if (i.Element(P + "txBody")?.Element(A + "lstStyle") is { } l) chain.Add(l);
        var txStyles = ctx.Master?.Element(P + "txStyles");
        var masterStyle = role switch
        {
            PlaceholderRole.Title or PlaceholderRole.CenteredTitle => txStyles?.Element(P + "titleStyle"),
            PlaceholderRole.None => txStyles?.Element(P + "otherStyle"),
            _ => txStyles?.Element(P + "bodyStyle"),
        };
        if (masterStyle is not null) chain.Add(masterStyle);
        return chain;
    }

    private static XElement? LevelProps(IEnumerable<XElement> chain, int level, Func<XElement, bool> has)
    {
        foreach (var list in chain)
        {
            var lvl = list.Element(A + $"lvl{level + 1}pPr");
            if (lvl is not null && has(lvl)) return lvl;
        }
        return null;
    }

    private static TextBody ReadTextBody(XElement txBody, List<XElement> chain, List<XElement> inherited, PlaceholderRole role, SlideTheme theme, string effectiveDefault, string modelDefault)
    {
        var body = new TextBody();
        var bodyPr = txBody.Element(A + "bodyPr");
        var inheritedBodyPr = inherited.Select(i => i.Element(P + "txBody")?.Element(A + "bodyPr")).Where(b => b is not null).ToList();
        string? BodyAttr(string name) => (string?)bodyPr?.Attribute(name) ?? inheritedBodyPr.Select(b => (string?)b!.Attribute(name)).FirstOrDefault(v => v is not null);

        body.Anchor = BodyAttr("anchor") switch
        {
            "ctr" => VerticalAnchor.Middle,
            "b" => VerticalAnchor.Bottom,
            "t" => VerticalAnchor.Top,
            _ => role is PlaceholderRole.Title ? VerticalAnchor.Middle : role is PlaceholderRole.CenteredTitle ? VerticalAnchor.Bottom : VerticalAnchor.Top,
        };
        body.Wrap = BodyAttr("wrap") != "none";
        if (ParseInt(BodyAttr("lIns")) is { } l) body.InsetLeft = l / Ns.EmuPerPoint;
        if (ParseInt(BodyAttr("rIns")) is { } r) body.InsetRight = r / Ns.EmuPerPoint;
        if (ParseInt(BodyAttr("tIns")) is { } t) body.InsetTop = t / Ns.EmuPerPoint;
        if (ParseInt(BodyAttr("bIns")) is { } b) body.InsetBottom = b / Ns.EmuPerPoint;
        var fontScale = (ParseInt((string?)bodyPr?.Element(A + "normAutofit")?.Attribute("fontScale")) ?? 100000) / 100000.0;

        foreach (var p in txBody.Elements(A + "p"))
        {
            var pPr = p.Element(A + "pPr");
            var level = Math.Clamp((int?)pPr?.Attribute("lvl") ?? 0, 0, 8);
            var para = new TextParagraph { Level = Math.Min(level, 4) };
            var algn = (string?)pPr?.Attribute("algn") ?? (string?)LevelProps(chain, level, x => x.Attribute("algn") is not null)?.Attribute("algn");
            para.Align = algn switch
            {
                "ctr" => TextAlign.Center,
                "r" => TextAlign.Right,
                "just" or "dist" => TextAlign.Justify,
                "l" => TextAlign.Left,
                _ => role is PlaceholderRole.CenteredTitle or PlaceholderRole.Subtitle ? TextAlign.Center : TextAlign.Left,
            };
            bool HasBullet(XElement x) => x.Element(A + "buNone") is not null || x.Element(A + "buChar") is not null || x.Element(A + "buAutoNum") is not null || x.Element(A + "buBlip") is not null;
            var bulletSource = pPr is not null && HasBullet(pPr) ? pPr : LevelProps(chain, level, HasBullet);
            para.Bullet = bulletSource is null
                ? role == PlaceholderRole.Body ? BulletKind.Bullet : BulletKind.None
                : bulletSource.Element(A + "buAutoNum") is not null ? BulletKind.Number
                : bulletSource.Element(A + "buChar") is not null || bulletSource.Element(A + "buBlip") is not null ? BulletKind.Bullet
                : BulletKind.None;
            if (pPr?.Element(A + "lnSpc")?.Element(A + "spcPct") is { } spc && ParseInt((string?)spc.Attribute("val")) is { } sv) para.LineSpacing = Math.Clamp(sv / 100000.0, 0.5, 3);
            if (pPr?.Element(A + "spcBef")?.Element(A + "spcPts") is { } bef && ParseInt((string?)bef.Attribute("val")) is { } bv) para.SpaceBefore = bv / 100.0;

            var levelDefaults = LevelProps(chain, level, x => x.Element(A + "defRPr") is not null)?.Element(A + "defRPr");
            var defaultSize = TextDefaults.Size(role, para.Level);
            foreach (var node in p.Elements())
            {
                if (node.Name.LocalName is not ("r" or "br" or "fld")) continue;
                var rPr = node.Element(A + "rPr");
                var run = new TextRun
                {
                    Text = node.Name.LocalName == "br" ? "\v" : (string?)node.Element(A + "t") ?? "",
                    Bold = Flag(rPr, levelDefaults, "b"),
                    Italic = Flag(rPr, levelDefaults, "i"),
                    Underline = ((string?)rPr?.Attribute("u") ?? (string?)levelDefaults?.Attribute("u")) is { } u && u != "none",
                    Strike = ((string?)rPr?.Attribute("strike") ?? (string?)levelDefaults?.Attribute("strike")) is { } s && s != "noStrike",
                };
                var sz = ParseInt((string?)rPr?.Attribute("sz")) ?? ParseInt((string?)levelDefaults?.Attribute("sz"));
                if (sz is { } size)
                {
                    var pts = Math.Round(size / 100.0 * fontScale, 1);
                    run.Size = Math.Abs(pts - defaultSize) < 0.05 ? null : pts;
                }
                var colorElement = rPr?.Element(A + "solidFill")?.Elements().FirstOrDefault() ?? levelDefaults?.Element(A + "solidFill")?.Elements().FirstOrDefault();
                var actual = ResolveColor(colorElement, theme) ?? effectiveDefault;
                run.Color = theme.Resolve(actual) == theme.Resolve(modelDefault) ? null : actual;
                var latin = (string?)rPr?.Element(A + "latin")?.Attribute("typeface") ?? (string?)levelDefaults?.Element(A + "latin")?.Attribute("typeface");
                if (latin is not null && !latin.StartsWith('+')) run.Font = latin;
                if (para.Runs.Count > 0 && para.Runs[^1].SameFormat(run)) para.Runs[^1].Text += run.Text;
                else para.Runs.Add(run);
            }
            body.Paragraphs.Add(para);
        }
        if (body.Paragraphs.Count == 0) body.Paragraphs.Add(new TextParagraph());
        return body;
    }

    private static bool Flag(XElement? rPr, XElement? defaults, string name) =>
        ((string?)rPr?.Attribute(name) ?? (string?)defaults?.Attribute(name)) is "1" or "true";

    private static SlideElement? ReadPicture(XElement pic, SlideContext ctx)
    {
        var blipId = (string?)pic.Element(P + "blipFill")?.Element(A + "blip")?.Attribute(R + "embed");
        byte[] data = Array.Empty<byte>();
        var contentType = "image/png";
        if (blipId is not null && ctx.Part.TryGetPartById(blipId, out var part) && part is ImagePart image)
        {
            data = ReadAll(image);
            contentType = image.ContentType;
        }

        var nvPr = pic.Element(P + "nvPicPr")?.Element(P + "nvPr");
        var video = nvPr?.Element(A + "videoFile");
        var audio = nvPr?.Element(A + "audioFile");
        SlideElement element;
        if (video is not null || audio is not null)
        {
            var media = new MediaElement { Kind = video is not null ? MediaKind.Video : MediaKind.Audio, Poster = data, PosterContentType = contentType };
            var embedId = (string?)nvPr!.Descendants(Ns.P14 + "media").FirstOrDefault()?.Attribute(R + "embed");
            var linkId = (string?)(video ?? audio)!.Attribute(R + "link");
            var reference = ctx.Part.DataPartReferenceRelationships.FirstOrDefault(r => r.Id == embedId)
                            ?? ctx.Part.DataPartReferenceRelationships.FirstOrDefault(r => r.Id == linkId);
            if (reference?.DataPart is { } dataPart)
            {
                using var s = dataPart.GetStream();
                using var copy = new MemoryStream();
                s.CopyTo(copy);
                media.Data = copy.ToArray();
                media.ContentType = dataPart.ContentType;
                var name = (string?)pic.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("name");
                var ext = Path.GetExtension(dataPart.Uri.OriginalString);
                media.FileName = name is { Length: > 0 } && Path.HasExtension(name) ? name : "multimedia" + ext;
            }
            else return null; // multimedia vinculada a un archivo externo: no está dentro del documento
            element = media;
        }
        else
        {
            if (data.Length == 0) return null;
            element = new PictureElement { Data = data, ContentType = contentType, Description = (string?)pic.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("descr") };
        }

        if (!ApplyXfrm(element, pic.Element(P + "spPr")?.Element(A + "xfrm")))
        {
            // Imagen dentro de un marcador sin posición propia: hereda la del marcador del diseño.
            var inherited = InheritedPlaceholders(pic, ctx).Select(i => i.Element(P + "spPr")?.Element(A + "xfrm")).FirstOrDefault(x => x is not null);
            if (!ApplyXfrm(element, inherited)) return null;
        }
        return element;
    }

    private static byte[] ReadAll(OpenXmlPart part)
    {
        using var s = part.GetStream(FileMode.Open, FileAccess.Read);
        using var ms = new MemoryStream();
        s.CopyTo(ms);
        return ms.ToArray();
    }

    private static SlideElement? ReadGraphicFrame(XElement frame, SlideContext ctx)
    {
        var data = frame.Element(A + "graphic")?.Element(A + "graphicData");
        if (data is null) return null;
        var uri = (string?)data.Attribute("uri");
        SlideElement? element = null;
        if (uri == Ns.TableUri && data.Element(A + "tbl") is { } tbl) element = ReadTable(tbl, ctx);
        else if (uri == Ns.ChartUri && (string?)data.Element(C + "chart")?.Attribute(R + "id") is { } chartId
                 && ctx.Part.TryGetPartById(chartId, out var part) && part is ChartPart chartPart)
            element = ReadChart(Load(chartPart));
        if (element is null) return null;
        if (!ApplyXfrm(element, frame.Element(P + "xfrm"))) return null;
        if (element is TableElement table)
        {
            // El tamaño real de la tabla es la suma de columnas y filas.
            table.Width = table.ColumnWidths.Sum();
            table.Height = Math.Max(table.Height, table.RowHeights.Sum());
        }
        return element;
    }

    private static TableElement? ReadTable(XElement tbl, SlideContext ctx)
    {
        var table = new TableElement();
        var tblPr = tbl.Element(A + "tblPr");
        table.HeaderRow = (string?)tblPr?.Attribute("firstRow") is "1" or "true";
        table.BandedRows = (string?)tblPr?.Attribute("bandRow") is "1" or "true";
        table.ColumnWidths = tbl.Element(A + "tblGrid")?.Elements(A + "gridCol").Select(g => Math.Max(10, Ns.Pt((string?)g.Attribute("w")))).ToList() ?? new();
        if (table.ColumnWidths.Count == 0) return null;
        foreach (var tr in tbl.Elements(A + "tr"))
        {
            table.RowHeights.Add(Math.Max(12, Ns.Pt((string?)tr.Attribute("h"))));
            var row = new List<TableCell>();
            foreach (var tc in tr.Elements(A + "tc"))
            {
                var cell = new TableCell();
                var txBody = tc.Element(A + "txBody");
                var rowIndex = table.Rows.Count;
                var textDefault = table.HeaderRow && rowIndex == 0 ? "lt1" : "tx1";
                cell.Text = txBody is null ? TextBody.Of("") : ReadTextBody(txBody, new List<XElement>(), new List<XElement>(), PlaceholderRole.None, ctx.Theme, textDefault, textDefault);
                if (table.HeaderRow && rowIndex == 0)
                    foreach (var run in cell.Text.AllRuns) run.Bold = false; // la negrita del encabezado la pone el estilo
                var tcPr = tc.Element(A + "tcPr");
                cell.Text.Anchor = (string?)tcPr?.Attribute("anchor") switch { "ctr" => VerticalAnchor.Middle, "b" => VerticalAnchor.Bottom, _ => VerticalAnchor.Top };
                cell.Fill = FillOf(tcPr, ctx.Theme, out _);
                row.Add(cell);
            }
            while (row.Count < table.ColumnCount) row.Add(new TableCell { Text = TextBody.Of("") });
            if (row.Count > table.ColumnCount) row = row.Take(table.ColumnCount).ToList();
            table.Rows.Add(row);
        }
        if (table.Rows.Count == 0) return null;
        table.Height = table.RowHeights.Sum();

        // Los rellenos que coinciden con el estilo de la tabla se guardan como "automáticos".
        for (var r = 0; r < table.RowCount; r++)
        for (var c = 0; c < table.ColumnCount; c++)
        {
            var fill = table.Rows[r][c].Fill;
            table.Rows[r][c].Fill = null;
            if (fill is not null && fill != TableStyle.CellFill(table, ctx.Theme, r, c)) table.Rows[r][c].Fill = fill;
        }
        return table;
    }

    private static ChartElement? ReadChart(XElement space)
    {
        var plot = space.Descendants(C + "plotArea").FirstOrDefault();
        if (plot is null) return null;
        ChartKind? kind = null;
        XElement? chartNode = null;
        foreach (var e in plot.Elements())
        {
            kind = e.Name.LocalName switch
            {
                "barChart" or "bar3DChart" => (string?)e.Element(C + "barDir")?.Attribute("val") == "bar" ? ChartKind.Bar : ChartKind.Column,
                "lineChart" or "line3DChart" or "stockChart" or "radarChart" => ChartKind.Line,
                "areaChart" or "area3DChart" => ChartKind.Area,
                "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart" => ChartKind.Pie,
                "scatterChart" or "bubbleChart" => ChartKind.Scatter,
                _ => null,
            };
            if (kind is not null)
            {
                chartNode = e;
                break;
            }
        }
        if (kind is null || chartNode is null) return null;

        static List<string> Points(XElement? source)
        {
            var cache = source?.Descendants().FirstOrDefault(d => d.Name.LocalName is "strCache" or "numCache" or "strLit" or "numLit");
            if (cache is null) return new List<string>();
            // El archivo declara cuántos puntos hay; se limita para que un valor absurdo no agote la memoria.
            const int maxPoints = 100_000;
            var points = cache.Elements(C + "pt").ToList();
            var declared = ParseInt((string?)cache.Element(C + "ptCount")?.Attribute("val")) ?? 0;
            var used = points.Select(p => (ParseInt((string?)p.Attribute("idx")) ?? 0) + 1).DefaultIfEmpty(0).Max();
            var count = (int)Math.Clamp(Math.Max(declared, used), 0, maxPoints);
            var values = Enumerable.Repeat("", count).ToList();
            foreach (var pt in points)
            {
                var idx = ParseInt((string?)pt.Attribute("idx")) ?? 0;
                if (idx >= 0 && idx < count) values[(int)idx] = (string?)pt.Element(C + "v") ?? "";
            }
            return values;
        }

        var chart = new ChartElement { Kind = kind.Value, Categories = new(), Series = new() };
        foreach (var ser in chartNode.Elements(C + "ser"))
        {
            var catSource = ser.Element(C + "cat") ?? ser.Element(C + "xVal");
            var valSource = ser.Element(C + "val") ?? ser.Element(C + "yVal");
            if (chart.Categories.Count == 0) chart.Categories = Points(catSource);
            var name = Points(ser.Element(C + "tx")).FirstOrDefault() ?? (string?)ser.Element(C + "tx")?.Element(C + "v") ?? "";
            var values = Points(valSource).Select(v => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : (double?)null).ToList();
            chart.Series.Add(new ChartSeriesData { Name = name.Length > 0 ? name : $"Serie {chart.Series.Count + 1}", Values = values });
        }
        var length = chart.Series.Select(s => s.Values.Count).DefaultIfEmpty(0).Max();
        if (chart.Categories.Count < length)
            for (var i = chart.Categories.Count; i < length; i++) chart.Categories.Add((i + 1).ToString(CultureInfo.InvariantCulture));
        chart.Title = string.Concat(space.Descendants(C + "title").FirstOrDefault()?.Descendants(A + "t").Select(t => t.Value) ?? Array.Empty<string>());
        chart.ShowLegend = space.Descendants(C + "legend").Any();
        return chart;
    }

    private static GroupElement? ReadGroup(XElement grp, SlideContext ctx)
    {
        var xfrm = grp.Element(P + "grpSpPr")?.Element(A + "xfrm");
        var outer = XfrmOf(xfrm);
        var chOff = xfrm?.Element(A + "chOff");
        var chExt = xfrm?.Element(A + "chExt");
        Func<SlideElement, SlideElement>? map = null;
        if (outer is { } o && chOff is not null && chExt is not null)
        {
            var cx = Ns.Pt((string?)chOff.Attribute("x"));
            var cy = Ns.Pt((string?)chOff.Attribute("y"));
            var cw = Ns.Pt((string?)chExt.Attribute("cx"));
            var ch = Ns.Pt((string?)chExt.Attribute("cy"));
            var sx = cw > 0 ? o.W / cw : 1;
            var sy = ch > 0 ? o.H / ch : 1;
            map = child =>
            {
                child.SetBounds(o.X + (child.X - cx) * sx, o.Y + (child.Y - cy) * sy, child.Width * sx, child.Height * sy);
                return child;
            };
        }
        var group = new GroupElement();
        foreach (var child in ShapeChildren(grp))
            if (ReadElement(child, ctx, map) is { } element) group.Children.Add(element);
        if (group.Children.Count == 0) return null;
        group.FitToChildren();
        if (outer is { } r) group.Rotation = r.Rot;
        return group;
    }

    // ─────────────────────────────── Notas, transiciones ───────────────────────────────

    private static string ReadNotes(SlidePart part)
    {
        if (part.NotesSlidePart is not { } notes) return "";
        var xml = Load(notes);
        var body = xml.Descendants(P + "sp").FirstOrDefault(sp => sp.Descendants(P + "ph").Any(ph => (string?)ph.Attribute("type") == "body"));
        if (body is null) return "";
        var lines = body.Descendants(A + "p").Select(p => string.Concat(p.Elements().Select(n => n.Name.LocalName switch
        {
            "r" or "fld" => (string?)n.Element(A + "t") ?? "",
            "br" => "\n",
            _ => "",
        })));
        return string.Join("\n", lines).TrimEnd();
    }

    private static SlideTransition ReadTransition(XElement sld)
    {
        var result = new SlideTransition();
        var t = sld.Element(P + "transition") ?? sld.Elements(Mc + "AlternateContent").Select(a => (a.Element(Mc + "Fallback") ?? a.Element(Mc + "Choice"))?.Element(P + "transition")).FirstOrDefault(x => x is not null)
                ?? sld.Descendants(P + "transition").FirstOrDefault();
        if (t is null) return result;
        var choiceDur = sld.Descendants(P + "transition").Select(x => (string?)x.Attribute(Ns.P14 + "dur")).FirstOrDefault(d => d is not null);
        result.DurationMs = double.TryParse(choiceDur, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d
            : (string?)t.Attribute("spd") switch { "fast" => 500, "slow" => 1000, _ => 750 };
        result.AdvanceOnClick = (string?)t.Attribute("advClick") is not ("0" or "false");
        if (ParseInt((string?)t.Attribute("advTm")) is { } adv) result.AdvanceAfterMs = adv;
        var effect = t.Elements().FirstOrDefault(e => e.Name.Namespace == P && e.Name.LocalName != "sndAc" && e.Name.LocalName != "extLst");
        var dir = (string?)effect?.Attribute("dir");
        result.Direction = dir switch { "r" => TransitionDirection.Right, "u" => TransitionDirection.Up, "d" => TransitionDirection.Down, _ => TransitionDirection.Left };
        result.Kind = effect?.Name.LocalName switch
        {
            null => TransitionKind.None,
            "fade" or "dissolve" => TransitionKind.Fade,
            "push" => TransitionKind.Push,
            "wipe" or "strips" or "wedge" or "wheel" or "circle" or "diamond" or "plus" => TransitionKind.Wipe,
            "split" or "blinds" or "checker" or "comb" or "randomBar" => TransitionKind.Split,
            "cover" or "pull" => TransitionKind.Cover,
            "zoom" or "newsflash" => TransitionKind.Zoom,
            _ => TransitionKind.Fade,
        };
        if (effect?.Name.LocalName == "split")
            result.Direction = (string?)effect.Attribute("orient") == "horz" ? TransitionDirection.Up : TransitionDirection.Left;
        return result;
    }
}
