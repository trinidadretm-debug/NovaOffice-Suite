namespace NovaOffice.Slides.Engine;

/// <summary>Plantillas integradas de NovaSlides (contenido generado, sin archivos externos).</summary>
public static class SlidesTemplates
{
    public static Presentation Create(string templateId) => templateId switch
    {
        "slides.negocio" => Business(),
        _ => Presentation.CreateBlank(),
    };

    private static void SetText(Slide slide, int placeholderIndex, params string[] lines)
    {
        var shape = slide.Elements.OfType<ShapeElement>().First(s => s.IsPlaceholder && (placeholderIndex == 0 ? TextDefaults.IsHeading(s.Role) : s.PlaceholderIndex == placeholderIndex));
        var first = shape.Text.Paragraphs.FirstOrDefault() ?? new TextParagraph();
        var bold = first.Runs.FirstOrDefault()?.Bold == true;
        shape.Text.Paragraphs = lines.Select(line =>
        {
            var level = 0;
            while (line.StartsWith("  ", StringComparison.Ordinal)) { level++; line = line[2..]; }
            var p = TextParagraph.Of(line, first.Align, first.Bullet, level);
            foreach (var r in p.Runs) r.Bold = bold;
            return p;
        }).ToList();
    }

    private static Slide Add(Presentation p, SlideLayout layout, string notes)
    {
        var slide = SlideFactory.Create(p, layout);
        slide.Notes = notes;
        slide.Transition = new SlideTransition { Kind = TransitionKind.Fade, DurationMs = 700 };
        p.Slides.Add(slide);
        return slide;
    }

    private static T Place<T>(Slide slide, T element) where T : SlideElement
    {
        element.Id = slide.NextElementId();
        slide.Elements.Add(element);
        return element;
    }

    private static void Animate(Slide slide, SlideElement element, AnimationEffect effect, AnimationTrigger trigger, double delay = 0) =>
        slide.Animations.Add(new SlideAnimation { ElementId = element.Id, Effect = effect, Trigger = trigger, DelayMs = delay, DurationMs = 500 });

    private static Presentation Business()
    {
        var p = new Presentation { Theme = SlideThemes.Nova, Title = "Propuesta de servicios" };

        // 1. Portada
        var cover = Add(p, SlideLayout.Title, "Saludo y presentación personal. Agradecer el tiempo y explicar que la propuesta dura unos 15 minutos.");
        SetText(cover, 0, "Propuesta de servicios");
        SetText(cover, 1, "Mantenimiento integral de oficinas · Santo Domingo, 2026");

        // 2. Agenda
        var agenda = Add(p, SlideLayout.TitleAndContent, "Recorrer la agenda rápidamente. Preguntar si hay algún punto que el cliente quiera priorizar.");
        SetText(agenda, 0, "Agenda");
        SetText(agenda, 1, "Quiénes somos", "El reto de hoy y nuestra solución", "Plan de trabajo", "Inversión mensual", "Resultados esperados y próximos pasos");

        // 3. Quiénes somos
        var about = Add(p, SlideLayout.TwoContent, "Destacar la experiencia local y los clientes del sector financiero y de salud.");
        SetText(about, 0, "Quiénes somos");
        SetText(about, 1, "Empresa dominicana fundada en 2014", "Técnicos certificados en electricidad, climatización y plomería", "Respuesta en menos de 4 horas en el Gran Santo Domingo", "Contratos flexibles, sin permanencia mínima");
        var right = about.Elements.OfType<ShapeElement>().First(s => s.PlaceholderIndex == 2);
        about.Elements.Remove(right);
        var stats = new[] { ("12", "años de experiencia", "accent1"), ("250+", "clientes activos", "accent2"), ("98 %", "de satisfacción", "accent3") };
        for (var i = 0; i < stats.Length; i++)
        {
            var (number, label, color) = stats[i];
            var circle = Place(about, SlideFactory.Shape(ShapeGeometry.Ellipse, 520 + i * 128, 190, 112, 112));
            circle.Fill = color;
            circle.Text = TextBody.Of(number, TextAlign.Center);
            circle.Text.Anchor = VerticalAnchor.Middle;
            foreach (var r in circle.Text.AllRuns) { r.Bold = true; r.Size = 26; }
            var caption = Place(about, SlideFactory.TextBox(508 + i * 128, 310, 136, 60, label));
            caption.Text.Paragraphs[0].Align = TextAlign.Center;
            foreach (var r in caption.Text.AllRuns) r.Size = 14;
            Animate(about, circle, AnimationEffect.Zoom, i == 0 ? AnimationTrigger.OnClick : AnimationTrigger.AfterPrevious);
            Animate(about, caption, AnimationEffect.Fade, AnimationTrigger.WithPrevious);
        }

        // 4. Reto y solución
        var compare = Add(p, SlideLayout.Comparison, "Contrastar el costo de las averías imprevistas con el mantenimiento preventivo.");
        SetText(compare, 0, "El reto y nuestra solución");
        SetText(compare, 1, "Hoy");
        SetText(compare, 2, "Averías que detienen la operación", "Proveedores distintos para cada problema", "Costos imprevisibles cada mes");
        SetText(compare, 3, "Con NovaServicios");
        SetText(compare, 4, "Mantenimiento preventivo programado", "Un solo contacto para todo el edificio", "Cuota fija y reportes mensuales");

        // 5. Plan de trabajo (cheurones)
        var plan = Add(p, SlideLayout.TitleOnly, "Explicar cada fase. El diagnóstico es gratuito y dura una semana.");
        SetText(plan, 0, "Plan de trabajo");
        var phases = new[] { ("Diagnóstico", "Semana 1"), ("Propuesta", "Semana 2"), ("Implementación", "Semanas 3-6"), ("Seguimiento", "Mensual") };
        for (var i = 0; i < phases.Length; i++)
        {
            var chevron = Place(plan, SlideFactory.Shape(ShapeGeometry.Chevron, 66 + i * 208, 200, 212, 110));
            chevron.Fill = $"accent{i + 1}";
            chevron.Text = TextBody.Of(phases[i].Item1, TextAlign.Center);
            chevron.Text.Anchor = VerticalAnchor.Middle;
            foreach (var r in chevron.Text.AllRuns) { r.Bold = true; r.Size = 18; }
            var when = Place(plan, SlideFactory.TextBox(86 + i * 208, 326, 172, 40, phases[i].Item2));
            when.Text.Paragraphs[0].Align = TextAlign.Center;
            foreach (var r in when.Text.AllRuns) { r.Size = 16; r.Color = "tx2"; }
            Animate(plan, chevron, AnimationEffect.FlyIn, i == 0 ? AnimationTrigger.OnClick : AnimationTrigger.AfterPrevious);
            Animate(plan, when, AnimationEffect.Fade, AnimationTrigger.WithPrevious);
        }

        // 6. Inversión (tabla)
        var price = Add(p, SlideLayout.TitleOnly, "Los precios incluyen ITBIS. Mencionar el descuento del 10 % por contrato anual.");
        SetText(price, 0, "Inversión mensual");
        var table = Place(price, TableElement.Create(5, 3, 66, 150, 828, 46));
        string[][] rows =
        {
            new[] { "Servicio", "Frecuencia", "Precio (RD$)" },
            new[] { "Climatización", "Mensual", "18,500" },
            new[] { "Electricidad y plomería", "Quincenal", "12,000" },
            new[] { "Limpieza técnica", "Semanal", "9,800" },
            new[] { "Total mensual", "", "40,300" },
        };
        table.ColumnWidths = new() { 400, 214, 214 };
        for (var r = 0; r < rows.Length; r++)
        for (var c = 0; c < 3; c++)
        {
            var cell = table.Rows[r][c];
            cell.Text = TextBody.Of(rows[r][c], c == 2 ? TextAlign.Right : TextAlign.Left);
            cell.Text.Anchor = VerticalAnchor.Middle;
            foreach (var run in cell.Text.AllRuns) { run.Size = 18; run.Bold = r == rows.Length - 1; }
        }

        // 7. Resultados (gráfico)
        var results = Add(p, SlideLayout.TitleOnly, "El ahorro viene de evitar reparaciones de emergencia. Cifras basadas en clientes similares.");
        SetText(results, 0, "Ahorro estimado (miles de RD$)");
        var chart = Place(results, new ChartElement
        {
            X = 96, Y = 140, Width = 768, Height = 360,
            Kind = Calc.Engine.ChartKind.Column,
            Title = "",
            Categories = new() { "T1", "T2", "T3", "T4" },
            Series = new()
            {
                new() { Name = "Sin contrato", Values = new() { 95, 110, 102, 120 } },
                new() { Name = "Con NovaServicios", Values = new() { 60, 58, 55, 52 } },
            },
            Name = "Gráfico de ahorro",
        });
        Animate(results, chart, AnimationEffect.Wipe, AnimationTrigger.AfterPrevious);

        // 8. Cierre
        var thanks = Add(p, SlideLayout.Title, "Abrir el turno de preguntas y acordar la fecha del diagnóstico gratuito.");
        SetText(thanks, 0, "¡Gracias!");
        SetText(thanks, 1, "contacto@novaservicios.do · 809-555-0123");

        foreach (var s in p.Slides) s.EnsureIds();
        return p;
    }
}
