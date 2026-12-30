using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Slides.Rendering;

namespace NovaOffice.Slides.Tests;

/// <summary>Patrón de diapositivas, pie de página y temas personalizados.</summary>
public class MasterTests
{
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAFklEQVR42mP8z8DwnwEJMDIwMDAwAAAhGAMB/2p1nwAAAABJRU5ErkJggg==");

    private static Presentation Build()
    {
        var p = new Presentation
        {
            Theme = SlideThemes.Oceano with { Name = "Empresa", MajorFont = "Georgia", Accents = new[] { "#112233", "#223344", "#334455", "#445566", "#556677", "#667788" }, Decoration = ThemeDecoration.TopBand },
            Footer = new SlideFooter("Informe & cuentas", true, true),
        };
        p.Slides.Add(SlideFactory.Create(p, SlideLayout.Title));
        p.Slides.Add(SlideFactory.Create(p, SlideLayout.TitleAndContent));
        p.Slides.Add(SlideFactory.Create(p, SlideLayout.Blank));
        p.Slides[2].HideMasterShapes = true;
        p.Master.Elements.Add(new PictureElement { Id = 1, X = 800, Y = 20, Width = 100, Height = 50, Data = Png, ContentType = "image/png", Name = "Logo" });
        var line = SlideFactory.Shape(ShapeGeometry.Rectangle, 0, 100, 960, 4);
        line.Name = "Línea";
        p.Master.Elements.Add(line);
        return p;
    }

    [Fact]
    public void El_patron_el_pie_y_el_tema_van_y_vuelven()
    {
        var original = Build();
        var bytes = PptxWriter.ToBytes(original);
        using (var doc = PresentationDocument.Open(new MemoryStream(bytes), false))
        {
            var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).Select(e => $"{e.Path?.XPath}: {e.Description}").ToList();
            Assert.True(errors.Count == 0, string.Join("\n", errors.Take(10)));
            var ids = doc.PresentationPart!.SlideMasterParts.Single().SlideMaster!.Descendants<DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties>().Select(x => x.Id!.Value).ToList();
            Assert.Equal(ids.Count, ids.Distinct().Count());
        }

        // Dos vueltas: nada se duplica ni se pierde al volver a guardar.
        var back = PptxReader.Read(PptxWriter.ToBytes(PptxReader.Read(bytes)));
        Assert.Equal(original.Footer, back.Footer);
        Assert.Equal(original.Theme with { Accents = back.Theme.Accents }, back.Theme);
        Assert.Equal(original.Theme.Accents, back.Theme.Accents);
        Assert.Equal(new[] { "Logo", "Línea" }, back.Master.Elements.Select(e => e.Name));
        Assert.Equal(Png, ((PictureElement)back.Master.Elements[0]).Data);
        Assert.Equal(new[] { false, false, true }, back.Slides.Select(s => s.HideMasterShapes));
        Assert.Equal(original.Slides.Select(s => s.Elements.Count), back.Slides.Select(s => s.Elements.Count));
    }

    [Fact]
    public void El_fondo_lleva_el_patron_salvo_donde_se_oculta()
    {
        var p = Build();
        string Names(Slide s) => string.Join(",", PptxWriter.BackgroundElements(s, p).Select(e => e is ShapeElement { Text.Paragraphs.Count: > 0 } t && e.Name.Contains("mero") ? t.Text.Paragraphs[0].Runs[0].Text : e.Name));
        const string deco = "Decoración del tema,Decoración del tema";
        Assert.Equal(deco + ",Logo,Línea", Names(p.Slides[0])); // el título no lleva pie
        Assert.Equal(deco + ",Logo,Línea,Pie de página,2", Names(p.Slides[1]));
        Assert.Equal("Pie de página,3", Names(p.Slides[2]));
        Assert.DoesNotContain("Logo", Names(p.Master)); // sus elementos son el contenido que se edita
        Sta.Run(() => Assert.Equal(6 + p.Slides[1].Elements.Count, SlideRenderer.Build(p.Slides[1], p).Children.Count));
    }

    [Fact]
    public void Lo_que_guarda_NovaSlides_no_da_avisos_de_perdida() =>
        Assert.Empty(NovaOffice.Core.Storage.OfficeLossScanner.Scan(new MemoryStream(PptxWriter.ToBytes(Build())), ".pptx"));

    [Fact]
    public void Deshacer_recupera_el_patron()
    {
        var p = Build();
        var before = p.Clone();
        p.Master.Elements.Clear();
        p.Footer = SlideFooter.None;
        p.RestoreFrom(before);
        Assert.Equal(2, p.Master.Elements.Count);
        Assert.Equal("Informe & cuentas", p.Footer.Text);
    }

    [Fact]
    public void Los_temas_integrados_se_siguen_reconociendo()
    {
        foreach (var theme in SlideThemes.All)
        {
            var p = new Presentation { Theme = theme };
            p.Slides.Add(SlideFactory.Create(p, SlideLayout.Title));
            Assert.Same(theme, PptxReader.Read(PptxWriter.ToBytes(p)).Theme);
        }
    }
}
