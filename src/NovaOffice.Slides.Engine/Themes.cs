namespace NovaOffice.Slides.Engine;

/// <summary>Temas integrados (colores, fuentes, fondo y adorno).</summary>
public static class SlideThemes
{
    public static readonly SlideTheme Nova = new()
    {
        Name = "Nova",
        Dark1 = "#1F2329", Light1 = "#FFFFFF", Dark2 = "#3A3F47", Light2 = "#F6F2EE",
        Accents = new[] { "#C43E1C", "#E8833A", "#2B579A", "#217346", "#7A4FA8", "#C9A227" },
        MajorFont = "Segoe UI Semibold", MinorFont = "Segoe UI",
        Decoration = ThemeDecoration.BottomBar,
    };

    public static readonly SlideTheme Oceano = new()
    {
        Name = "Océano",
        Dark1 = "#0E2A47", Light1 = "#FFFFFF", Dark2 = "#1C4E7A", Light2 = "#D8E9F5",
        Accents = new[] { "#3FC1C9", "#F5A65B", "#7FD1AE", "#F25F5C", "#A3A1FB", "#FFD166" },
        MajorFont = "Segoe UI Semibold", MinorFont = "Segoe UI",
        IsDark = true, BackgroundTo = "#1B4F7C",
        Decoration = ThemeDecoration.LeftBar,
    };

    public static readonly SlideTheme Bosque = new()
    {
        Name = "Bosque",
        Dark1 = "#1E2B22", Light1 = "#F7F9F4", Dark2 = "#2F4A36", Light2 = "#E3ECDD",
        Accents = new[] { "#2E7D4F", "#8DB255", "#D9A441", "#4E8FB0", "#B5523B", "#6B5B95" },
        MajorFont = "Georgia", MinorFont = "Segoe UI",
        Decoration = ThemeDecoration.TopBand,
    };

    public static readonly SlideTheme Grafito = new()
    {
        Name = "Grafito",
        Dark1 = "#1C1D21", Light1 = "#F2F2F2", Dark2 = "#2C2E33", Light2 = "#C9CCD1",
        Accents = new[] { "#F4B400", "#FF7043", "#4FC3F7", "#81C784", "#BA68C8", "#E57373" },
        MajorFont = "Segoe UI Light", MinorFont = "Segoe UI",
        IsDark = true,
        Decoration = ThemeDecoration.Corner,
    };

    public static readonly SlideTheme Arena = new()
    {
        Name = "Arena",
        Dark1 = "#3B2F2A", Light1 = "#FBF7F0", Dark2 = "#6B4E3D", Light2 = "#EFE4D2",
        Accents = new[] { "#C8553D", "#E0A458", "#588B8B", "#93A57B", "#8D6A9F", "#D6A2AD" },
        MajorFont = "Georgia", MinorFont = "Segoe UI",
        Decoration = ThemeDecoration.BottomBar,
    };

    public static readonly SlideTheme Medianoche = new()
    {
        Name = "Medianoche",
        Dark1 = "#151A30", Light1 = "#FFFFFF", Dark2 = "#2B2350", Light2 = "#E4DFF7",
        Accents = new[] { "#FF5E8A", "#8C7CFF", "#2EC4B6", "#FFB84D", "#5AB0FF", "#C3F584" },
        MajorFont = "Segoe UI Semibold", MinorFont = "Segoe UI",
        IsDark = true, BackgroundTo = "#2E2156",
    };

    public static readonly SlideTheme Simple = new()
    {
        Name = "Simple",
        Dark1 = "#000000", Light1 = "#FFFFFF", Dark2 = "#44546A", Light2 = "#E7E6E6",
        Accents = new[] { "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47" },
        MajorFont = "Calibri Light", MinorFont = "Calibri",
    };

    public static readonly SlideTheme Caribe = new()
    {
        Name = "Caribe",
        Dark1 = "#12343B", Light1 = "#FFFFFF", Dark2 = "#2D545E", Light2 = "#E1F2F1",
        Accents = new[] { "#00A6A6", "#FF6F59", "#F2C14E", "#3D5A80", "#6A994E", "#B56576" },
        MajorFont = "Segoe UI Semibold", MinorFont = "Segoe UI",
        Decoration = ThemeDecoration.Corner,
    };

    public static readonly IReadOnlyList<SlideTheme> All = new[] { Nova, Oceano, Bosque, Grafito, Arena, Medianoche, Simple, Caribe };

    /// <summary>Busca un tema integrado con el mismo nombre y colores (para reconocerlo al abrir un archivo).</summary>
    public static SlideTheme? Match(SlideTheme theme) => All.FirstOrDefault(t =>
        t.Name == theme.Name && t.Dark1 == theme.Dark1 && t.Light1 == theme.Light1 && t.Dark2 == theme.Dark2 && t.Light2 == theme.Light2
        && t.IsDark == theme.IsDark && t.BackgroundTo == theme.BackgroundTo && t.MajorFont == theme.MajorFont && t.MinorFont == theme.MinorFont
        && t.Decoration == theme.Decoration && t.Accents.SequenceEqual(theme.Accents));
}

/// <summary>Crea diapositivas con los marcadores de cada diseño.</summary>
public static class SlideFactory
{
    public static readonly IReadOnlyList<(SlideLayout Layout, string Name)> Layouts = new[]
    {
        (SlideLayout.Title, "Diapositiva de título"),
        (SlideLayout.TitleAndContent, "Título y objetos"),
        (SlideLayout.SectionHeader, "Encabezado de sección"),
        (SlideLayout.TwoContent, "Dos objetos"),
        (SlideLayout.Comparison, "Comparación"),
        (SlideLayout.TitleOnly, "Sólo el título"),
        (SlideLayout.Blank, "En blanco"),
    };

    public static string LayoutName(SlideLayout layout) => Layouts.First(l => l.Layout == layout).Name;

    /// <summary>Texto de ayuda que se muestra en un marcador vacío (sólo al editar).</summary>
    public static string Prompt(PlaceholderRole role) => role switch
    {
        PlaceholderRole.CenteredTitle or PlaceholderRole.Title => "Haga clic para agregar título",
        PlaceholderRole.Subtitle => "Haga clic para agregar subtítulo",
        PlaceholderRole.Body => "Haga clic para agregar texto",
        _ => "",
    };

    /// <summary>Marcadores de un diseño, en coordenadas de una diapositiva de 960 × 540 escaladas al tamaño real.</summary>
    public static List<ShapeElement> Placeholders(SlideLayout layout, double width, double height)
    {
        var sx = width / 960;
        var sy = height / 540;
        ShapeElement P(PlaceholderRole role, int index, double x, double y, double w, double h, VerticalAnchor anchor, TextAlign align, BulletKind bullet, bool bold = false)
        {
            var shape = new ShapeElement
            {
                Role = role,
                PlaceholderIndex = index,
                X = x * sx, Y = y * sy, Width = w * sx, Height = h * sy,
                Text = new TextBody { Anchor = anchor },
                Name = role switch
                {
                    PlaceholderRole.CenteredTitle or PlaceholderRole.Title => "Título",
                    PlaceholderRole.Subtitle => "Subtítulo",
                    _ => $"Marcador de texto {index}",
                },
            };
            var p = TextParagraph.Of("", align, bullet);
            shape.Text.Paragraphs.Add(p);
            if (bold) p.Runs.Add(new TextRun { Text = "", Bold = true });
            return shape;
        }

        var list = new List<ShapeElement>();
        switch (layout)
        {
            case SlideLayout.Title:
                list.Add(P(PlaceholderRole.CenteredTitle, 0, 120, 120, 720, 170, VerticalAnchor.Bottom, TextAlign.Center, BulletKind.None));
                list.Add(P(PlaceholderRole.Subtitle, 1, 120, 300, 720, 110, VerticalAnchor.Top, TextAlign.Center, BulletKind.None));
                break;
            case SlideLayout.TitleAndContent:
                list.Add(P(PlaceholderRole.Title, 0, 66, 30, 828, 96, VerticalAnchor.Middle, TextAlign.Left, BulletKind.None));
                list.Add(P(PlaceholderRole.Body, 1, 66, 140, 828, 340, VerticalAnchor.Top, TextAlign.Left, BulletKind.Bullet));
                break;
            case SlideLayout.SectionHeader:
                list.Add(P(PlaceholderRole.Title, 0, 66, 130, 828, 220, VerticalAnchor.Bottom, TextAlign.Left, BulletKind.None));
                list.Add(P(PlaceholderRole.Body, 1, 66, 362, 828, 110, VerticalAnchor.Top, TextAlign.Left, BulletKind.None));
                break;
            case SlideLayout.TwoContent:
                list.Add(P(PlaceholderRole.Title, 0, 66, 30, 828, 96, VerticalAnchor.Middle, TextAlign.Left, BulletKind.None));
                list.Add(P(PlaceholderRole.Body, 1, 66, 140, 404, 340, VerticalAnchor.Top, TextAlign.Left, BulletKind.Bullet));
                list.Add(P(PlaceholderRole.Body, 2, 490, 140, 404, 340, VerticalAnchor.Top, TextAlign.Left, BulletKind.Bullet));
                break;
            case SlideLayout.Comparison:
                list.Add(P(PlaceholderRole.Title, 0, 66, 30, 828, 96, VerticalAnchor.Middle, TextAlign.Left, BulletKind.None));
                list.Add(P(PlaceholderRole.Body, 1, 66, 136, 404, 54, VerticalAnchor.Bottom, TextAlign.Left, BulletKind.None, bold: true));
                list.Add(P(PlaceholderRole.Body, 2, 66, 196, 404, 284, VerticalAnchor.Top, TextAlign.Left, BulletKind.Bullet));
                list.Add(P(PlaceholderRole.Body, 3, 490, 136, 404, 54, VerticalAnchor.Bottom, TextAlign.Left, BulletKind.None, bold: true));
                list.Add(P(PlaceholderRole.Body, 4, 490, 196, 404, 284, VerticalAnchor.Top, TextAlign.Left, BulletKind.Bullet));
                break;
            case SlideLayout.TitleOnly:
                list.Add(P(PlaceholderRole.Title, 0, 66, 30, 828, 96, VerticalAnchor.Middle, TextAlign.Left, BulletKind.None));
                break;
        }
        return list;
    }

    public static Slide Create(Presentation presentation, SlideLayout layout)
    {
        var slide = new Slide { Layout = layout };
        slide.Elements.AddRange(Placeholders(layout, presentation.SlideWidth, presentation.SlideHeight));
        slide.EnsureIds();
        return slide;
    }

    /// <summary>
    /// Cambia el diseño de una diapositiva: el contenido de los marcadores pasa a los marcadores
    /// equivalentes del nuevo diseño; lo que no cabe se conserva como cuadro de texto.
    /// </summary>
    public static void ApplyLayout(Presentation presentation, Slide slide, SlideLayout layout)
    {
        var old = slide.Elements.OfType<ShapeElement>().Where(s => s.IsPlaceholder).ToList();
        var fresh = Placeholders(layout, presentation.SlideWidth, presentation.SlideHeight);
        var oldTitle = old.FirstOrDefault(s => TextDefaults.IsHeading(s.Role));
        var oldOthers = old.Where(s => !TextDefaults.IsHeading(s.Role)).ToList();
        var newTitle = fresh.FirstOrDefault(s => TextDefaults.IsHeading(s.Role));
        var newOthers = fresh.Where(s => !TextDefaults.IsHeading(s.Role)).ToList();

        void Move(ShapeElement from, ShapeElement to)
        {
            var text = from.Text.Clone();
            text.Anchor = to.Text.Anchor;
            var defaultAlign = to.Text.Paragraphs.FirstOrDefault()?.Align ?? TextAlign.Left;
            var defaultBullet = to.Text.Paragraphs.FirstOrDefault()?.Bullet ?? BulletKind.None;
            foreach (var p in text.Paragraphs)
            {
                if (from.Role != to.Role)
                {
                    p.Align = defaultAlign;
                    p.Bullet = defaultBullet;
                }
            }
            to.Text = text;
            to.Id = from.Id;
        }

        var kept = new List<ShapeElement>();
        if (oldTitle is not null)
        {
            if (newTitle is not null) Move(oldTitle, newTitle);
            else if (!oldTitle.Text.IsEmpty) kept.Add(oldTitle);
        }
        for (var i = 0; i < oldOthers.Count; i++)
        {
            if (i < newOthers.Count) Move(oldOthers[i], newOthers[i]);
            else if (!oldOthers[i].Text.IsEmpty) kept.Add(oldOthers[i]);
        }
        foreach (var k in kept)
        {
            // Sin marcador equivalente: se conserva el texto como cuadro de texto normal.
            k.Role = PlaceholderRole.None;
            k.PlaceholderIndex = 0;
        }

        var insertAt = 0;
        var result = new List<SlideElement>();
        foreach (var e in slide.Elements)
        {
            if (e is ShapeElement { IsPlaceholder: true } s && !kept.Contains(s)) continue;
            result.Add(e);
        }
        result.InsertRange(insertAt, fresh);
        slide.Elements = result;
        slide.Layout = layout;
        slide.EnsureIds();
    }

    /// <summary>Nueva forma con el estilo predeterminado (relleno del color de énfasis 1, texto centrado).</summary>
    public static ShapeElement Shape(ShapeGeometry geometry, double x, double y, double w, double h)
    {
        var shape = new ShapeElement
        {
            Geometry = geometry,
            X = x, Y = y, Width = w, Height = h,
            Fill = geometry is ShapeGeometry.Line or ShapeGeometry.Arrow ? null : "accent1",
            LineColor = geometry is ShapeGeometry.Line or ShapeGeometry.Arrow ? "accent1" : null,
            LineWidth = geometry is ShapeGeometry.Line or ShapeGeometry.Arrow ? 2.25 : 1.5,
            Name = GeometryName(geometry),
            Text = new TextBody { Anchor = VerticalAnchor.Middle },
        };
        shape.Text.Paragraphs.Add(TextParagraph.Of("", TextAlign.Center));
        return shape;
    }

    public static ShapeElement TextBox(double x, double y, double w, double h, string text = "")
    {
        var box = new ShapeElement { X = x, Y = y, Width = w, Height = h, Name = "Cuadro de texto", Text = TextBody.Of(text) };
        return box;
    }

    public static string GeometryName(ShapeGeometry g) => g switch
    {
        ShapeGeometry.Rectangle => "Rectángulo",
        ShapeGeometry.RoundRectangle => "Rectángulo redondeado",
        ShapeGeometry.Ellipse => "Elipse",
        ShapeGeometry.Triangle => "Triángulo",
        ShapeGeometry.RightTriangle => "Triángulo rectángulo",
        ShapeGeometry.Diamond => "Rombo",
        ShapeGeometry.Parallelogram => "Paralelogramo",
        ShapeGeometry.Trapezoid => "Trapecio",
        ShapeGeometry.Pentagon => "Pentágono",
        ShapeGeometry.Hexagon => "Hexágono",
        ShapeGeometry.Octagon => "Octágono",
        ShapeGeometry.Chevron => "Cheurón",
        ShapeGeometry.RightArrow => "Flecha derecha",
        ShapeGeometry.LeftArrow => "Flecha izquierda",
        ShapeGeometry.UpArrow => "Flecha arriba",
        ShapeGeometry.DownArrow => "Flecha abajo",
        ShapeGeometry.Star5 => "Estrella",
        ShapeGeometry.Heart => "Corazón",
        ShapeGeometry.Plus => "Cruz",
        ShapeGeometry.Callout => "Bocadillo",
        ShapeGeometry.Line => "Línea",
        ShapeGeometry.Arrow => "Flecha",
        _ => "Forma",
    };
}
