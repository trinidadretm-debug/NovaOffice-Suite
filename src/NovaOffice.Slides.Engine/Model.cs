using System.Globalization;
using NovaOffice.Calc.Engine;

namespace NovaOffice.Slides.Engine;

// Unidades: puntos tipográficos (1/72 de pulgada). Una diapositiva 16:9 mide 960 × 540 pt
// (13,333 × 7,5 pulgadas, igual que PowerPoint). 1 pt = 12 700 EMU en el archivo .pptx.
//
// Colores: "#RRGGBB" o un color del tema ("tx1", "bg1", "tx2", "bg2", "accent1"…"accent6").
// Los colores del tema se resuelven al dibujar, así que cambiar el tema recolorea la presentación.

public enum SlideLayout { Title, TitleAndContent, SectionHeader, TwoContent, Comparison, TitleOnly, Blank }

public enum PlaceholderRole { None, CenteredTitle, Title, Subtitle, Body }

public enum ShapeGeometry
{
    Rectangle, RoundRectangle, Ellipse, Triangle, RightTriangle, Diamond, Parallelogram, Trapezoid, Pentagon,
    Hexagon, Octagon, Chevron, RightArrow, LeftArrow, UpArrow, DownArrow, Star5, Heart, Plus, Callout, Line, Arrow,
}

public enum TextAlign { Left, Center, Right, Justify }

public enum VerticalAnchor { Top, Middle, Bottom }

public enum BulletKind { None, Bullet, Number }

public enum MediaKind { Video, Audio }

public enum TransitionKind { None, Fade, Push, Wipe, Split, Cover, Zoom }

public enum TransitionDirection { Left, Right, Up, Down }

public enum AnimationEffect { Appear, Fade, FlyIn, Wipe, Zoom }

public enum AnimationTrigger { OnClick, WithPrevious, AfterPrevious }

public enum ThemeDecoration { None, BottomBar, LeftBar, TopBand, Corner }

/// <summary>Fragmento de texto con el mismo formato.</summary>
public sealed class TextRun
{
    public string Text { get; set; } = "";
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }
    public bool Strike { get; set; }
    /// <summary>Tamaño en puntos; null = el predeterminado del marcador (título 40, cuerpo 24…).</summary>
    public double? Size { get; set; }
    /// <summary>null = color de texto del tema (o blanco dentro de formas con relleno).</summary>
    public string? Color { get; set; }
    /// <summary>null = fuente del tema (títulos o cuerpo).</summary>
    public string? Font { get; set; }

    public TextRun Clone() => (TextRun)MemberwiseClone();

    public bool SameFormat(TextRun o) => Bold == o.Bold && Italic == o.Italic && Underline == o.Underline && Strike == o.Strike
                                         && Size == o.Size && Color == o.Color && Font == o.Font;
}

public sealed class TextParagraph
{
    public List<TextRun> Runs { get; set; } = new();
    public TextAlign Align { get; set; }
    public BulletKind Bullet { get; set; }
    /// <summary>Nivel de esquema 0-4 (sangría).</summary>
    public int Level { get; set; }
    /// <summary>Interlineado (1 = sencillo).</summary>
    public double LineSpacing { get; set; } = 1;
    /// <summary>Espacio antes del párrafo, en puntos.</summary>
    public double SpaceBefore { get; set; }

    public string PlainText => string.Concat(Runs.Select(r => r.Text));

    public TextParagraph Clone() => new()
    {
        Runs = Runs.Select(r => r.Clone()).ToList(),
        Align = Align,
        Bullet = Bullet,
        Level = Level,
        LineSpacing = LineSpacing,
        SpaceBefore = SpaceBefore,
    };

    public static TextParagraph Of(string text, TextAlign align = TextAlign.Left, BulletKind bullet = BulletKind.None, int level = 0) => new()
    {
        Runs = text.Length > 0 ? new List<TextRun> { new() { Text = text } } : new List<TextRun>(),
        Align = align,
        Bullet = bullet,
        Level = level,
    };
}

/// <summary>Texto de una forma: párrafos, anclaje vertical y márgenes internos.</summary>
public sealed class TextBody
{
    public List<TextParagraph> Paragraphs { get; set; } = new();
    public VerticalAnchor Anchor { get; set; } = VerticalAnchor.Top;
    public bool Wrap { get; set; } = true;
    public double InsetLeft { get; set; } = 7.2;
    public double InsetRight { get; set; } = 7.2;
    public double InsetTop { get; set; } = 3.6;
    public double InsetBottom { get; set; } = 3.6;

    public bool IsEmpty => Paragraphs.All(p => p.Runs.All(r => r.Text.Length == 0));

    public string PlainText => string.Join("\n", Paragraphs.Select(p => p.PlainText));

    public IEnumerable<TextRun> AllRuns => Paragraphs.SelectMany(p => p.Runs);

    public TextBody Clone() => new()
    {
        Paragraphs = Paragraphs.Select(p => p.Clone()).ToList(),
        Anchor = Anchor,
        Wrap = Wrap,
        InsetLeft = InsetLeft,
        InsetRight = InsetRight,
        InsetTop = InsetTop,
        InsetBottom = InsetBottom,
    };

    public static TextBody Of(string text, TextAlign align = TextAlign.Left, BulletKind bullet = BulletKind.None)
    {
        var body = new TextBody();
        foreach (var line in text.Split('\n')) body.Paragraphs.Add(TextParagraph.Of(line.TrimEnd('\r'), align, bullet));
        return body;
    }
}

/// <summary>Elemento de una diapositiva. La posición está en puntos desde la esquina superior izquierda.</summary>
public abstract class SlideElement
{
    public int Id { get; set; }
    public string Name { get; set; } = "";
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    /// <summary>Giro en grados, en el sentido de las agujas del reloj.</summary>
    public double Rotation { get; set; }
    public bool FlipH { get; set; }
    public bool FlipV { get; set; }

    public double Right => X + Width;
    public double Bottom => Y + Height;

    public abstract SlideElement Clone();

    protected T CopyBase<T>(T copy) where T : SlideElement
    {
        copy.Id = Id;
        copy.Name = Name;
        copy.X = X;
        copy.Y = Y;
        copy.Width = Width;
        copy.Height = Height;
        copy.Rotation = Rotation;
        copy.FlipH = FlipH;
        copy.FlipV = FlipV;
        return copy;
    }

    /// <summary>Mueve el elemento (y sus hijos, si es un grupo).</summary>
    public virtual void Offset(double dx, double dy)
    {
        X += dx;
        Y += dy;
    }

    /// <summary>Cambia el tamaño y la posición (los grupos escalan a sus hijos).</summary>
    public virtual void SetBounds(double x, double y, double width, double height)
    {
        X = x;
        Y = y;
        Width = Math.Max(1, width);
        Height = Math.Max(1, height);
    }
}

/// <summary>Forma geométrica con texto opcional. Un cuadro de texto es un rectángulo sin relleno ni borde.</summary>
public sealed class ShapeElement : SlideElement
{
    public ShapeGeometry Geometry { get; set; } = ShapeGeometry.Rectangle;
    public PlaceholderRole Role { get; set; }
    /// <summary>Índice del marcador en el diseño (cuerpo izquierdo = 1, derecho = 2…).</summary>
    public int PlaceholderIndex { get; set; }
    /// <summary>null = sin relleno.</summary>
    public string? Fill { get; set; }
    /// <summary>null = sin borde.</summary>
    public string? LineColor { get; set; }
    public double LineWidth { get; set; } = 1.5;
    public TextBody Text { get; set; } = new();

    public bool IsPlaceholder => Role != PlaceholderRole.None;
    public bool IsLine => Geometry is ShapeGeometry.Line or ShapeGeometry.Arrow;

    public override SlideElement Clone() => CopyBase(new ShapeElement
    {
        Geometry = Geometry,
        Role = Role,
        PlaceholderIndex = PlaceholderIndex,
        Fill = Fill,
        LineColor = LineColor,
        LineWidth = LineWidth,
        Text = Text.Clone(),
    });
}

public sealed class PictureElement : SlideElement
{
    /// <summary>Bytes de la imagen (inmutables: las copias comparten el arreglo).</summary>
    public byte[] Data { get; set; } = Array.Empty<byte>();
    public string ContentType { get; set; } = "image/png";
    public string? Description { get; set; }

    public override SlideElement Clone() => CopyBase(new PictureElement { Data = Data, ContentType = ContentType, Description = Description });
}

public sealed class TableCell
{
    public TextBody Text { get; set; } = new() { Anchor = VerticalAnchor.Middle };
    /// <summary>null = el del estilo de la tabla (encabezado de color, filas alternas).</summary>
    public string? Fill { get; set; }

    public TableCell Clone() => new() { Text = Text.Clone(), Fill = Fill };
}

public sealed class TableElement : SlideElement
{
    public List<List<TableCell>> Rows { get; set; } = new();
    public List<double> ColumnWidths { get; set; } = new();
    public List<double> RowHeights { get; set; } = new();
    public bool HeaderRow { get; set; } = true;
    public bool BandedRows { get; set; } = true;
    public string Accent { get; set; } = "accent1";

    public int RowCount => Rows.Count;
    public int ColumnCount => ColumnWidths.Count;

    public static TableElement Create(int rows, int columns, double x, double y, double width, double rowHeight = 32)
    {
        var table = new TableElement { X = x, Y = y, Width = width, Height = rows * rowHeight };
        for (var c = 0; c < columns; c++) table.ColumnWidths.Add(width / columns);
        for (var r = 0; r < rows; r++)
        {
            table.RowHeights.Add(rowHeight);
            table.Rows.Add(Enumerable.Range(0, columns).Select(_ => new TableCell { Text = TextBody.Of("") }).ToList());
        }
        foreach (var cell in table.Rows.SelectMany(r => r)) cell.Text.Anchor = VerticalAnchor.Middle;
        return table;
    }

    public override SlideElement Clone() => CopyBase(new TableElement
    {
        Rows = Rows.Select(r => r.Select(c => c.Clone()).ToList()).ToList(),
        ColumnWidths = ColumnWidths.ToList(),
        RowHeights = RowHeights.ToList(),
        HeaderRow = HeaderRow,
        BandedRows = BandedRows,
        Accent = Accent,
    });

    public override void SetBounds(double x, double y, double width, double height)
    {
        var sx = Width > 0 ? Math.Max(1, width) / Width : 1;
        var sy = Height > 0 ? Math.Max(1, height) / Height : 1;
        for (var i = 0; i < ColumnWidths.Count; i++) ColumnWidths[i] *= sx;
        for (var i = 0; i < RowHeights.Count; i++) RowHeights[i] *= sy;
        base.SetBounds(x, y, width, height);
    }

    public void InsertRow(int index)
    {
        Rows.Insert(index, Enumerable.Range(0, ColumnCount).Select(_ => new TableCell { Text = TextBody.Of("") }).ToList());
        var h = RowHeights.Count > 0 ? RowHeights[Math.Min(index, RowHeights.Count - 1)] : 32;
        RowHeights.Insert(index, h);
        foreach (var c in Rows[index]) c.Text.Anchor = VerticalAnchor.Middle;
        Height = RowHeights.Sum();
    }

    public void InsertColumn(int index)
    {
        foreach (var row in Rows) row.Insert(index, new TableCell { Text = TextBody.Of("") });
        foreach (var row in Rows) row[index].Text.Anchor = VerticalAnchor.Middle;
        var w = Width / (ColumnCount + 1);
        ColumnWidths.Insert(index, w);
        var scale = Width / ColumnWidths.Sum();
        for (var i = 0; i < ColumnWidths.Count; i++) ColumnWidths[i] *= scale;
    }

    public void DeleteRow(int index)
    {
        if (RowCount <= 1) return;
        Rows.RemoveAt(index);
        RowHeights.RemoveAt(index);
        Height = RowHeights.Sum();
    }

    public void DeleteColumn(int index)
    {
        if (ColumnCount <= 1) return;
        foreach (var row in Rows) row.RemoveAt(index);
        ColumnWidths.RemoveAt(index);
        var scale = Width / ColumnWidths.Sum();
        for (var i = 0; i < ColumnWidths.Count; i++) ColumnWidths[i] *= scale;
    }
}

public sealed class ChartSeriesData
{
    public string Name { get; set; } = "";
    public List<double?> Values { get; set; } = new();

    public ChartSeriesData Clone() => new() { Name = Name, Values = Values.ToList() };
}

/// <summary>Gráfico con sus datos propios (se guarda en el .pptx con su libro de Excel incrustado).</summary>
public sealed class ChartElement : SlideElement
{
    public ChartKind Kind { get; set; } = ChartKind.Column;
    public string Title { get; set; } = "";
    public bool ShowLegend { get; set; } = true;
    public List<string> Categories { get; set; } = new();
    public List<ChartSeriesData> Series { get; set; } = new();

    public override SlideElement Clone() => CopyBase(new ChartElement
    {
        Kind = Kind,
        Title = Title,
        ShowLegend = ShowLegend,
        Categories = Categories.ToList(),
        Series = Series.Select(s => s.Clone()).ToList(),
    });

    public static ChartElement CreateSample(double x, double y, double width, double height) => new()
    {
        X = x,
        Y = y,
        Width = width,
        Height = height,
        Title = "Ventas por trimestre",
        Categories = new() { "T1", "T2", "T3", "T4" },
        Series = new()
        {
            new() { Name = "2025", Values = new() { 120, 145, 160, 190 } },
            new() { Name = "2026", Values = new() { 135, 170, 182, 215 } },
        },
    };

    /// <summary>
    /// Convierte los datos en una hoja (categorías en la columna A, series en B, C…) para dibujar el
    /// gráfico con el motor de NovaCalc y para incrustar el libro en el archivo.
    /// </summary>
    public (Workbook Workbook, Worksheet Sheet, ChartModel Model) ToWorksheet()
    {
        var wb = new Workbook();
        var sheet = new Worksheet("Hoja1");
        wb.Sheets.Add(sheet);
        sheet.Set(new CellRef(0, 0), new Cell { Value = "" });
        for (var s = 0; s < Series.Count; s++) sheet.Set(new CellRef(0, s + 1), new Cell { Value = Series[s].Name.Length > 0 ? Series[s].Name : $"Serie {s + 1}" });
        for (var r = 0; r < Categories.Count; r++)
        {
            sheet.Set(new CellRef(r + 1, 0), new Cell { Value = Categories[r] });
            for (var s = 0; s < Series.Count; s++)
                if (r < Series[s].Values.Count && Series[s].Values[r] is double v)
                    sheet.Set(new CellRef(r + 1, s + 1), new Cell { Value = v });
        }
        var model = new ChartModel
        {
            Kind = Kind,
            Title = Title,
            ShowLegend = ShowLegend,
            Data = new RangeRef(0, 0, Math.Max(1, Categories.Count), Math.Max(1, Series.Count)),
        };
        return (wb, sheet, model);
    }
}

/// <summary>Video o audio incrustado, con una imagen de portada.</summary>
public sealed class MediaElement : SlideElement
{
    public MediaKind Kind { get; set; }
    public byte[] Data { get; set; } = Array.Empty<byte>();
    public string ContentType { get; set; } = "video/mp4";
    public string FileName { get; set; } = "video.mp4";
    /// <summary>Portada en PNG (la genera la interfaz al insertar).</summary>
    public byte[] Poster { get; set; } = Array.Empty<byte>();
    public string PosterContentType { get; set; } = "image/png";

    public string Extension => Path.GetExtension(FileName).ToLowerInvariant() is { Length: > 1 } e ? e : Kind == MediaKind.Video ? ".mp4" : ".mp3";

    public override SlideElement Clone() => CopyBase(new MediaElement
    {
        Kind = Kind, Data = Data, ContentType = ContentType, FileName = FileName, Poster = Poster, PosterContentType = PosterContentType,
    });
}

/// <summary>Varios elementos agrupados. Los hijos guardan coordenadas absolutas de la diapositiva.</summary>
public sealed class GroupElement : SlideElement
{
    public List<SlideElement> Children { get; set; } = new();

    public override SlideElement Clone() => CopyBase(new GroupElement { Children = Children.Select(c => c.Clone()).ToList() });

    public void FitToChildren()
    {
        if (Children.Count == 0) return;
        X = Children.Min(c => c.X);
        Y = Children.Min(c => c.Y);
        Width = Math.Max(1, Children.Max(c => c.Right) - X);
        Height = Math.Max(1, Children.Max(c => c.Bottom) - Y);
    }

    public override void Offset(double dx, double dy)
    {
        base.Offset(dx, dy);
        foreach (var c in Children) c.Offset(dx, dy);
    }

    public override void SetBounds(double x, double y, double width, double height)
    {
        width = Math.Max(1, width);
        height = Math.Max(1, height);
        var sx = Width > 0 ? width / Width : 1;
        var sy = Height > 0 ? height / Height : 1;
        foreach (var c in Children)
            c.SetBounds(x + (c.X - X) * sx, y + (c.Y - Y) * sy, c.Width * sx, c.Height * sy);
        base.SetBounds(x, y, width, height);
    }
}

/// <summary>Animación de entrada de un elemento.</summary>
public sealed class SlideAnimation
{
    public int ElementId { get; set; }
    public AnimationEffect Effect { get; set; } = AnimationEffect.Fade;
    public AnimationTrigger Trigger { get; set; } = AnimationTrigger.OnClick;
    public double DurationMs { get; set; } = 500;
    public double DelayMs { get; set; }

    public SlideAnimation Clone() => (SlideAnimation)MemberwiseClone();
}

public sealed class SlideTransition
{
    public TransitionKind Kind { get; set; }
    public TransitionDirection Direction { get; set; } = TransitionDirection.Left;
    public double DurationMs { get; set; } = 700;
    public bool AdvanceOnClick { get; set; } = true;
    /// <summary>Avance automático tras este tiempo (null = sólo al hacer clic).</summary>
    public double? AdvanceAfterMs { get; set; }

    public SlideTransition Clone() => (SlideTransition)MemberwiseClone();
}

public sealed class Slide
{
    public SlideLayout Layout { get; set; } = SlideLayout.TitleAndContent;
    public List<SlideElement> Elements { get; set; } = new();
    /// <summary>null = fondo del tema.</summary>
    public string? Background { get; set; }
    public string Notes { get; set; } = "";
    public bool Hidden { get; set; }
    /// <summary>No muestra los dibujos del patrón ni el adorno del tema en esta diapositiva.</summary>
    public bool HideMasterShapes { get; set; }
    public SlideTransition Transition { get; set; } = new();
    /// <summary>Animaciones en orden de reproducción.</summary>
    public List<SlideAnimation> Animations { get; set; } = new();

    public Slide Clone() => new()
    {
        Layout = Layout,
        Elements = Elements.Select(e => e.Clone()).ToList(),
        Background = Background,
        Notes = Notes,
        Hidden = Hidden,
        HideMasterShapes = HideMasterShapes,
        Transition = Transition.Clone(),
        Animations = Animations.Select(a => a.Clone()).ToList(),
    };

    /// <summary>Todos los elementos, incluidos los que están dentro de grupos.</summary>
    public IEnumerable<SlideElement> AllElements()
    {
        foreach (var e in Elements)
        {
            yield return e;
            if (e is GroupElement g)
                foreach (var c in Flatten(g)) yield return c;
        }
    }

    private static IEnumerable<SlideElement> Flatten(GroupElement g)
    {
        foreach (var c in g.Children)
        {
            yield return c;
            if (c is GroupElement inner)
                foreach (var x in Flatten(inner)) yield return x;
        }
    }

    public int NextElementId() => AllElements().Select(e => e.Id).DefaultIfEmpty(1).Max() + 1;

    public ShapeElement? TitleShape => Elements.OfType<ShapeElement>().FirstOrDefault(s => s.Role is PlaceholderRole.Title or PlaceholderRole.CenteredTitle);

    /// <summary>Texto del título (para la lista de diapositivas, la vista del moderador y la IA).</summary>
    public string TitleText => TitleShape?.Text.PlainText.Replace('\n', ' ').Trim() ?? "";

    /// <summary>Asigna identificadores únicos a los elementos que no lo tienen (o repetidos).</summary>
    public void EnsureIds()
    {
        var used = new HashSet<int>();
        var next = Math.Max(2, NextElementId());
        foreach (var e in AllElements())
        {
            if (e.Id < 2 || !used.Add(e.Id))
            {
                var old = e.Id;
                e.Id = next++;
                used.Add(e.Id);
                foreach (var a in Animations.Where(a => a.ElementId == old && old >= 2)) a.ElementId = e.Id;
            }
        }
        Animations.RemoveAll(a => !used.Contains(a.ElementId));
    }
}

/// <summary>Tema: colores, fuentes, fondo y adorno del patrón de diapositivas.</summary>
public sealed record SlideTheme
{
    public string Name { get; init; } = "Nova";
    public string Dark1 { get; init; } = "#1F2329";
    public string Light1 { get; init; } = "#FFFFFF";
    public string Dark2 { get; init; } = "#3A3F47";
    public string Light2 { get; init; } = "#F3F1EE";
    public IReadOnlyList<string> Accents { get; init; } = new[] { "#C43E1C", "#E8833A", "#2B579A", "#217346", "#7A4FA8", "#C9A227" };
    public string MajorFont { get; init; } = "Segoe UI Semibold";
    public string MinorFont { get; init; } = "Segoe UI";
    /// <summary>Si es oscuro, el fondo usa Dark1 y el texto Light1 (como los temas oscuros de PowerPoint).</summary>
    public bool IsDark { get; init; }
    /// <summary>Segundo color del fondo (degradado vertical) o null para fondo liso.</summary>
    public string? BackgroundTo { get; init; }
    public ThemeDecoration Decoration { get; init; }

    public string Background => IsDark ? Dark1 : Light1;
    public string TextColor => IsDark ? Light1 : Dark1;

    /// <summary>Resuelve un color del tema o hexadecimal a "#RRGGBB".</summary>
    public string Resolve(string? color, string fallback = "#000000")
    {
        if (string.IsNullOrEmpty(color)) return fallback;
        var slash = color.IndexOf('/');
        if (slash > 0)
        {
            // "accent1/20" = color al 20 % mezclado con blanco (los tonos claros de las tablas).
            var baseColor = Resolve(color[..slash], fallback);
            return int.TryParse(color[(slash + 1)..], out var pct) ? ColorMath.Tint(baseColor, pct / 100.0) : baseColor;
        }
        if (color[0] == '#') return color.Length == 7 ? color.ToUpperInvariant() : fallback;
        return color switch
        {
            "tx1" or "dk1" when !IsDark => Dark1,
            "tx1" when IsDark => Light1,
            "bg1" or "lt1" when !IsDark => Light1,
            "bg1" when IsDark => Dark1,
            "dk1" => Dark1,
            "lt1" => Light1,
            "tx2" => IsDark ? Light2 : Dark2,
            "bg2" => IsDark ? Dark2 : Light2,
            "dk2" => Dark2,
            "lt2" => Light2,
            "accent1" => Accents[0],
            "accent2" => Accents[1],
            "accent3" => Accents[2],
            "accent4" => Accents[3],
            "accent5" => Accents[4],
            "accent6" => Accents[5],
            _ => fallback,
        };
    }

    public static readonly string[] ThemeColorTokens = { "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6" };

    public static bool IsThemeToken(string? color) => color is not null && ThemeColorTokens.Contains(color) || color is "dk1" or "lt1" or "dk2" or "lt2";
}

/// <summary>Presentación completa.</summary>
/// <summary>Pie de página y número que llevan las diapositivas.</summary>
public sealed record SlideFooter(string Text, bool ShowNumber, bool SkipTitle)
{
    public static readonly SlideFooter None = new("", false, false);

    public bool AppliesTo(Slide slide) => !(SkipTitle && slide.Layout == SlideLayout.Title);
}

public sealed class Presentation
{
    public double SlideWidth { get; set; } = 960;
    public double SlideHeight { get; set; } = 540;
    public SlideTheme Theme { get; set; } = SlideThemes.Nova;
    public List<Slide> Slides { get; set; } = new();
    /// <summary>Patrón: sus elementos se dibujan detrás del contenido en todas las diapositivas.</summary>
    public Slide Master { get; set; } = new() { Layout = SlideLayout.Blank };
    public SlideFooter Footer { get; set; } = SlideFooter.None;
    public string Title { get; set; } = "";
    public string Author { get; set; } = "";

    public bool IsWidescreen => Math.Abs(SlideWidth / SlideHeight - 16.0 / 9) < 0.01;

    public Presentation Clone() => new()
    {
        SlideWidth = SlideWidth,
        SlideHeight = SlideHeight,
        Theme = Theme,
        Slides = Slides.Select(s => s.Clone()).ToList(),
        Master = Master.Clone(),
        Footer = Footer,
        Title = Title,
        Author = Author,
    };

    /// <summary>Recupera el estado de una copia (deshacer/rehacer) conservando esta instancia.</summary>
    public void RestoreFrom(Presentation copy)
    {
        SlideWidth = copy.SlideWidth;
        SlideHeight = copy.SlideHeight;
        Theme = copy.Theme;
        Slides = copy.Slides.Select(s => s.Clone()).ToList();
        Master = copy.Master.Clone();
        Footer = copy.Footer;
        Title = copy.Title;
        Author = copy.Author;
    }

    public static Presentation CreateBlank()
    {
        var p = new Presentation();
        var title = SlideFactory.Create(p, SlideLayout.Title);
        p.Slides.Add(title);
        return p;
    }
}

/// <summary>Tamaños de letra predeterminados por tipo de marcador (en puntos).</summary>
public static class TextDefaults
{
    public static double Size(PlaceholderRole role, int level = 0) => role switch
    {
        PlaceholderRole.CenteredTitle => 54,
        PlaceholderRole.Title => 40,
        PlaceholderRole.Subtitle => 24,
        PlaceholderRole.Body => level switch { 0 => 24, 1 => 20, 2 => 18, _ => 16 },
        _ => 18,
    };

    public static bool IsHeading(PlaceholderRole role) => role is PlaceholderRole.CenteredTitle or PlaceholderRole.Title;

    public static string Format(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);
}

/// <summary>Operaciones de color sencillas sobre "#RRGGBB".</summary>
public static class ColorMath
{
    public static (byte R, byte G, byte B) Parse(string hex)
    {
        if (hex.Length != 7 || hex[0] != '#') return (0, 0, 0);
        return (Convert.ToByte(hex.Substring(1, 2), 16), Convert.ToByte(hex.Substring(3, 2), 16), Convert.ToByte(hex.Substring(5, 2), 16));
    }

    public static string ToHex(double r, double g, double b) =>
        $"#{(byte)Math.Clamp(Math.Round(r), 0, 255):X2}{(byte)Math.Clamp(Math.Round(g), 0, 255):X2}{(byte)Math.Clamp(Math.Round(b), 0, 255):X2}";

    /// <summary>Mezcla con blanco: <paramref name="amount"/> = 1 deja el color, 0 da blanco.</summary>
    public static string Tint(string hex, double amount)
    {
        var (r, g, b) = Parse(hex);
        return ToHex(255 - (255 - r) * amount, 255 - (255 - g) * amount, 255 - (255 - b) * amount);
    }

    /// <summary>Oscurece: <paramref name="amount"/> = 1 deja el color, 0 da negro.</summary>
    public static string Shade(string hex, double amount)
    {
        var (r, g, b) = Parse(hex);
        return ToHex(r * amount, g * amount, b * amount);
    }

    /// <summary>Luminosidad relativa aproximada (0 = negro, 1 = blanco).</summary>
    public static double Luminance(string hex)
    {
        var (r, g, b) = Parse(hex);
        return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    }

    /// <summary>Aplica lumMod/lumOff de DrawingML (porcentajes 0-100) en el espacio HSL.</summary>
    public static string LumModOff(string hex, double lumMod, double lumOff)
    {
        var (r8, g8, b8) = Parse(hex);
        double r = r8 / 255.0, g = g8 / 255.0, b = b8 / 255.0;
        var max = Math.Max(r, Math.Max(g, b));
        var min = Math.Min(r, Math.Min(g, b));
        var l = (max + min) / 2;
        double h = 0, s = 0;
        if (max - min > 1e-9)
        {
            var d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
            h /= 6;
        }
        l = Math.Clamp(l * lumMod / 100 + lumOff / 100, 0, 1);
        if (s < 1e-9) return ToHex(l * 255, l * 255, l * 255);
        var q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        var p = 2 * l - q;
        double Hue(double t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            if (t < 1.0 / 6) return p + (q - p) * 6 * t;
            if (t < 0.5) return q;
            if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
            return p;
        }
        return ToHex(Hue(h + 1.0 / 3) * 255, Hue(h) * 255, Hue(h - 1.0 / 3) * 255);
    }
}

/// <summary>Colores predeterminados de las tablas (encabezado y filas alternas), comunes al dibujo y al archivo.</summary>
public static class TableStyle
{
    public static string CellFill(TableElement table, SlideTheme theme, int row, int column)
    {
        var cell = table.Rows[row][column];
        if (cell.Fill is not null) return cell.Fill;
        if (table.HeaderRow && row == 0) return table.Accent;
        var bodyIndex = table.HeaderRow ? row - 1 : row;
        var banded = table.BandedRows && bodyIndex % 2 == 0;
        if (theme.IsDark) return banded ? "bg2" : "bg1";
        return banded ? table.Accent + "/25" : table.Accent + "/10";
    }

    public static string CellTextColor(TableElement table, int row) => table.HeaderRow && row == 0 ? "lt1" : "tx1";
}
