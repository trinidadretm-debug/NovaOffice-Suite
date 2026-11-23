using System.Windows.Documents;
using System.Windows.Media.Imaging;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;
using NovaOffice.Slides.Show;
using NovaOffice.Slides.Views;

namespace NovaOffice.Slides.Tests;

public class EditorTests
{
    [Fact]
    public void Editar_texto_sin_cambios_conserva_formato_y_colores_del_tema()
    {
        Sta.Run(() =>
        {
            var body = new TextBody
            {
                Paragraphs =
                {
                    new TextParagraph { Bullet = BulletKind.Bullet, Runs = { new TextRun { Text = "Uno ", Bold = true }, new TextRun { Text = "dos", Color = "accent2", Size = 30, Italic = true } } },
                    new TextParagraph { Bullet = BulletKind.Number, Level = 1, Runs = { new TextRun { Text = "Tres", Underline = true, Font = "Georgia" } } },
                    new TextParagraph { Align = TextAlign.Center, Runs = { new TextRun { Text = "Línea\vpartida" } } },
                },
            };
            var ctx = new FlowConvert.Context(PlaceholderRole.Body, SlideThemes.Nova, "tx1", false);
            var doc = new FlowDocument();
            FlowConvert.Load(doc, body, ctx);
            var back = FlowConvert.Save(doc, body, ctx);

            Assert.Equal(3, back.Paragraphs.Count);
            var p0 = back.Paragraphs[0];
            Assert.Equal(BulletKind.Bullet, p0.Bullet);
            Assert.True(p0.Runs[0].Bold);
            Assert.Null(p0.Runs[0].Size);
            Assert.Null(p0.Runs[0].Color);
            Assert.Equal("accent2", p0.Runs[1].Color);
            Assert.Equal(30, p0.Runs[1].Size);
            Assert.True(p0.Runs[1].Italic);
            Assert.Equal((BulletKind.Number, 1), (back.Paragraphs[1].Bullet, back.Paragraphs[1].Level));
            Assert.Equal("Georgia", back.Paragraphs[1].Runs[0].Font);
            Assert.True(back.Paragraphs[1].Runs[0].Underline);
            Assert.Equal(TextAlign.Center, back.Paragraphs[2].Align);
            Assert.Equal("Línea\vpartida", back.Paragraphs[2].PlainText);
        });
    }

    [Fact]
    public void Texto_escrito_en_el_editor_llega_al_modelo()
    {
        Sta.Run(() =>
        {
            var body = TextBody.Of("");
            var ctx = new FlowConvert.Context(PlaceholderRole.Title, SlideThemes.Grafito, "tx1", false);
            var doc = new FlowDocument();
            FlowConvert.Load(doc, body, ctx);
            var paragraph = (Paragraph)doc.Blocks.FirstBlock;
            paragraph.Inlines.Add(new Run("Nuevo título"));
            var back = FlowConvert.Save(doc, body, ctx);
            Assert.Equal("Nuevo título", back.PlainText);
            Assert.Null(back.Paragraphs[0].Runs[0].Color); // color de texto del tema oscuro = predeterminado
        });
    }

    [Fact]
    public void Todas_las_diapositivas_de_la_plantilla_se_dibujan_en_todos_los_temas()
    {
        Sta.Run(() =>
        {
            var p = SlidesTemplates.Create("slides.negocio");
            foreach (var theme in SlideThemes.All)
            {
                p.Theme = theme;
                foreach (var slide in p.Slides)
                {
                    var image = SlideImages.Render(slide, p, 320);
                    Assert.Equal(320, image.PixelWidth);
                    Assert.Equal(180, image.PixelHeight);
                }
            }
            var png = SlideImages.Png(SlideImages.Render(p.Slides[0], p, 1920));
            Assert.True(png.Length > 1000);
            var decoded = BitmapDecoder.Create(new MemoryStream(png), BitmapCreateOptions.None, BitmapCacheOption.OnLoad).Frames[0];
            Assert.Equal((1920, 1080), (decoded.PixelWidth, decoded.PixelHeight));
        });
    }

    [Fact]
    public void Iconos_y_portadas_se_generan_como_png()
    {
        Sta.Run(() =>
        {
            Assert.NotNull(SlideRenderer.Image(SlideImages.Icon("", "#C43E1C", 128)));
            Assert.NotNull(SlideRenderer.Image(SlideImages.MediaPoster(MediaKind.Video, "clip.mp4", "#C43E1C")));
            Assert.NotNull(SlideRenderer.Image(SlideImages.MediaPoster(MediaKind.Audio, "sonido.mp3", "#2B579A")));
        });
    }

    [Fact]
    public void Presentacion_avanza_por_clics_y_omite_diapositivas_ocultas()
    {
        var p = SlidesTemplates.Create("slides.negocio");
        p.Slides[1].Hidden = true;
        var show = new SlideShowController(p, 0);
        var shown = new List<(int Slide, bool Transition)>();
        var groups = new List<int>();
        show.SlideShown += t => shown.Add((show.SlideIndex, t));
        show.GroupPlayed += g => groups.Add(g);
        var ended = false;
        show.EndReached += () => ended = true;

        show.Begin();
        Assert.Equal(0, show.SlideIndex);
        show.Next();
        Assert.Equal(2, show.SlideIndex);           // la 2 está oculta
        Assert.Equal(1, show.Groups);              // Quiénes somos: un clic (círculos encadenados)
        show.Next();
        Assert.Equal(new[] { 0 }, groups);          // el clic reproduce la animación, no cambia de diapositiva
        Assert.Equal(2, show.SlideIndex);
        show.Next();
        Assert.Equal(3, show.SlideIndex);
        show.Previous();
        Assert.Equal(2, show.SlideIndex);
        Assert.Equal(show.Groups, show.Step);      // al volver, la diapositiva aparece completa
        Assert.False(shown[^1].Transition);

        for (var i = 0; i < 40 && !ended; i++) show.Next();
        Assert.True(ended);
        Assert.Equal(7, show.SlideIndex);
        var exit = false;
        show.ExitRequested += () => exit = true;
        show.Next();
        Assert.True(exit);
    }

    [Fact]
    public void Teclas_de_la_presentacion()
    {
        var p = SlidesTemplates.Create("slides.negocio");
        var show = new SlideShowController(p, 0);
        show.Begin();
        Assert.True(show.HandleKey(System.Windows.Input.Key.D6));
        Assert.True(show.HandleKey(System.Windows.Input.Key.Enter));
        Assert.Equal(5, show.SlideIndex);           // "6" + Entrar va a la diapositiva 6
        show.HandleKey(System.Windows.Input.Key.B);
        Assert.Equal(System.Windows.Media.Colors.Black, show.Blank);
        show.HandleKey(System.Windows.Input.Key.Right);
        Assert.Null(show.Blank);                    // con pantalla negra, avanzar sólo la quita
        Assert.Equal(5, show.SlideIndex);
        show.HandleKey(System.Windows.Input.Key.End);
        Assert.Equal(7, show.SlideIndex);
    }
}
