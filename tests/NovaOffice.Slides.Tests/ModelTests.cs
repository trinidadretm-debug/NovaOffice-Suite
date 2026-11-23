using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;

namespace NovaOffice.Slides.Tests;

public class ModelTests
{
    [Fact]
    public void Plantilla_de_negocio_tiene_ocho_diapositivas_con_notas()
    {
        var p = SlidesTemplates.Create("slides.negocio");
        Assert.Equal(8, p.Slides.Count);
        Assert.All(p.Slides, s => Assert.False(string.IsNullOrWhiteSpace(s.Notes)));
        Assert.Equal("Propuesta de servicios", p.Slides[0].TitleText);
        Assert.Contains(p.Slides, s => s.Elements.OfType<TableElement>().Any());
        Assert.Contains(p.Slides, s => s.Elements.OfType<ChartElement>().Any());
        Assert.All(p.Slides, s => Assert.All(s.Animations, a => Assert.Contains(s.AllElements(), e => e.Id == a.ElementId)));
        var back = PptxReader.Read(PptxWriter.ToBytes(p));
        Assert.Equal(p.Slides.Select(s => s.TitleText), back.Slides.Select(s => s.TitleText));
        Assert.Equal(p.Slides.Select(s => s.Animations.Count), back.Slides.Select(s => s.Animations.Count));
    }

    [Fact]
    public void Cambiar_diseno_conserva_el_contenido()
    {
        var p = new Presentation();
        var slide = SlideFactory.Create(p, SlideLayout.TwoContent);
        slide.TitleShape!.Text = TextBody.Of("Título");
        var bodies = slide.Elements.OfType<ShapeElement>().Where(s => s.Role == PlaceholderRole.Body).ToList();
        bodies[0].Text = TextBody.Of("Izquierda", bullet: BulletKind.Bullet);
        bodies[1].Text = TextBody.Of("Derecha", bullet: BulletKind.Bullet);
        var extra = SlideFactory.Shape(ShapeGeometry.Heart, 10, 10, 50, 50);
        extra.Id = slide.NextElementId();
        slide.Elements.Add(extra);

        SlideFactory.ApplyLayout(p, slide, SlideLayout.TitleAndContent);
        Assert.Equal(SlideLayout.TitleAndContent, slide.Layout);
        Assert.Equal("Título", slide.TitleText);
        Assert.Contains(slide.Elements, e => e is ShapeElement { Role: PlaceholderRole.Body } s && s.Text.PlainText == "Izquierda");
        // El segundo cuerpo no cabe en el nuevo diseño: se conserva como cuadro de texto.
        Assert.Contains(slide.Elements, e => e is ShapeElement { Role: PlaceholderRole.None } s && s.Text.PlainText == "Derecha");
        Assert.Contains(slide.Elements, e => e is ShapeElement { Geometry: ShapeGeometry.Heart });
        Assert.Equal(slide.AllElements().Count(), slide.AllElements().Select(e => e.Id).Distinct().Count());

        SlideFactory.ApplyLayout(p, slide, SlideLayout.Title);
        Assert.Equal(TextAlign.Center, slide.TitleShape!.Text.Paragraphs[0].Align);
    }

    [Fact]
    public void Clonar_y_restaurar_es_independiente()
    {
        var p = SlidesTemplates.Create("slides.negocio");
        var snapshot = p.Clone();
        p.Slides[0].TitleShape!.Text = TextBody.Of("Cambiado");
        p.Slides.RemoveAt(1);
        p.Theme = SlideThemes.Grafito;
        Assert.Equal("Propuesta de servicios", snapshot.Slides[0].TitleText);
        p.RestoreFrom(snapshot);
        Assert.Equal(8, p.Slides.Count);
        Assert.Equal("Propuesta de servicios", p.Slides[0].TitleText);
        Assert.Equal(SlideThemes.Nova, p.Theme);
        p.Slides[0].TitleShape!.Text = TextBody.Of("Otra vez");
        Assert.Equal("Propuesta de servicios", snapshot.Slides[0].TitleText);
    }

    [Fact]
    public void Grupo_escala_y_mueve_a_sus_hijos()
    {
        var a = SlideFactory.Shape(ShapeGeometry.Rectangle, 0, 0, 100, 50);
        var b = SlideFactory.Shape(ShapeGeometry.Rectangle, 100, 50, 100, 50);
        var g = new GroupElement { Children = { a, b } };
        g.FitToChildren();
        Assert.Equal((0.0, 0.0, 200.0, 100.0), (g.X, g.Y, g.Width, g.Height));
        g.SetBounds(10, 10, 400, 200);
        Assert.Equal((210.0, 110.0, 200.0, 100.0), (b.X, b.Y, b.Width, b.Height));
        g.Offset(5, 5);
        Assert.Equal((15.0, 15.0), (a.X, a.Y));
    }

    [Fact]
    public void Colores_del_tema_se_resuelven_segun_claro_u_oscuro()
    {
        Assert.Equal("#1F2329", SlideThemes.Nova.Resolve("tx1"));
        Assert.Equal("#FFFFFF", SlideThemes.Nova.Resolve("bg1"));
        Assert.Equal("#FFFFFF", SlideThemes.Oceano.Resolve("tx1"));
        Assert.Equal("#0E2A47", SlideThemes.Oceano.Resolve("bg1"));
        Assert.Equal("#C43E1C", SlideThemes.Nova.Resolve("accent1"));
        Assert.Equal("#F3D8D2", SlideThemes.Nova.Resolve("accent1/20"));
        Assert.Equal("#123456", SlideThemes.Nova.Resolve("#123456"));
        Assert.Equal("#808080", ColorMath.LumModOff("#000000", 100, 50.2));
    }

    [Fact]
    public void Animaciones_se_agrupan_por_clic()
    {
        var anims = new[]
        {
            new SlideAnimation { ElementId = 2, Trigger = AnimationTrigger.WithPrevious },
            new SlideAnimation { ElementId = 3, Trigger = AnimationTrigger.OnClick },
            new SlideAnimation { ElementId = 4, Trigger = AnimationTrigger.WithPrevious },
            new SlideAnimation { ElementId = 5, Trigger = AnimationTrigger.AfterPrevious },
            new SlideAnimation { ElementId = 6, Trigger = AnimationTrigger.OnClick },
        };
        var groups = AnimationXml.Group(anims);
        Assert.Equal(3, groups.Count);            // automático + 2 clics
        Assert.Single(groups[0]);
        Assert.Equal(2, groups[1].Count);          // [3,4] y luego [5]
        Assert.Equal(new[] { 3, 4 }, groups[1][0].Select(a => a.ElementId));
    }
}
