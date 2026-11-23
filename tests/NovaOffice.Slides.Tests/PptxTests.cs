using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Calc.Engine;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using Xunit.Abstractions;

namespace NovaOffice.Slides.Tests;

public class PptxTests
{
    private readonly ITestOutputHelper _output;

    public PptxTests(ITestOutputHelper output) => _output = output;

    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAFklEQVR42mP8z8DwnwEJMDIwMDAwAAAhGAMB/2p1nwAAAABJRU5ErkJggg==");

    /// <summary>Presentación con todos los tipos de elemento, transiciones y animaciones.</summary>
    private static Presentation BuildRich()
    {
        var p = new Presentation { Theme = SlideThemes.Oceano, Title = "Prueba", Author = "QA" };
        var s1 = SlideFactory.Create(p, SlideLayout.Title);
        s1.Elements.OfType<ShapeElement>().First(e => e.Role == PlaceholderRole.CenteredTitle).Text = TextBody.Of("Título «principal»", TextAlign.Center);
        s1.Notes = "Primera línea de notas\nSegunda línea";
        s1.Transition = new SlideTransition { Kind = TransitionKind.Push, Direction = TransitionDirection.Up, DurationMs = 1000, AdvanceAfterMs = 4000 };
        p.Slides.Add(s1);

        var s2 = SlideFactory.Create(p, SlideLayout.TitleAndContent);
        var body = s2.Elements.OfType<ShapeElement>().First(e => e.Role == PlaceholderRole.Body);
        body.Text.Paragraphs = new()
        {
            new TextParagraph { Bullet = BulletKind.Bullet, Runs = { new TextRun { Text = "Negrita ", Bold = true }, new TextRun { Text = "y cursiva roja", Italic = true, Color = "#FF0000", Size = 30, Font = "Georgia" } } },
            new TextParagraph { Bullet = BulletKind.Number, Level = 1, Runs = { new TextRun { Text = "Número\vcon salto", Underline = true } } },
            new TextParagraph { Bullet = BulletKind.None, Align = TextAlign.Right, LineSpacing = 1.5, SpaceBefore = 12, Runs = { new TextRun { Text = "Derecha", Color = "accent2", Strike = true } } },
        };
        var star = SlideFactory.Shape(ShapeGeometry.Star5, 600, 300, 120, 120);
        star.Id = s2.NextElementId();
        star.Rotation = 30;
        star.LineColor = "#00FF00";
        star.LineWidth = 3;
        star.Text = TextBody.Of("¡Hola!", TextAlign.Center);
        s2.Elements.Add(star);
        var arrow = SlideFactory.Shape(ShapeGeometry.Arrow, 100, 450, 300, 0);
        arrow.Id = s2.NextElementId();
        s2.Elements.Add(arrow);
        s2.Animations.Add(new SlideAnimation { ElementId = star.Id, Effect = AnimationEffect.FlyIn, Trigger = AnimationTrigger.OnClick, DurationMs = 800 });
        s2.Animations.Add(new SlideAnimation { ElementId = body.Id, Effect = AnimationEffect.Zoom, Trigger = AnimationTrigger.WithPrevious, DelayMs = 250 });
        s2.Animations.Add(new SlideAnimation { ElementId = arrow.Id, Effect = AnimationEffect.Wipe, Trigger = AnimationTrigger.AfterPrevious });
        s2.Background = "#102030";
        s2.Hidden = true;
        p.Slides.Add(s2);

        var s3 = SlideFactory.Create(p, SlideLayout.Blank);
        var pic = new PictureElement { Id = 10, X = 10, Y = 20, Width = 100, Height = 80, Data = Png, ContentType = "image/png", Description = "Logo" };
        var table = TableElement.Create(3, 2, 200, 40, 400);
        table.Id = 11;
        table.Rows[0][0].Text = TextBody.Of("Encabezado");
        table.Rows[1][1].Text = TextBody.Of("RD$ 1,500", TextAlign.Right);
        table.Rows[2][0].Fill = "#FFFF00";
        var chart = ChartElement.CreateSample(500, 250, 400, 250);
        chart.Id = 12;
        chart.Kind = ChartKind.Line;
        var video = new MediaElement { Id = 13, Kind = MediaKind.Video, X = 50, Y = 300, Width = 320, Height = 180, Data = Encoding.ASCII.GetBytes("fake mp4 data"), ContentType = "video/mp4", FileName = "clip.mp4", Poster = Png };
        var audio = new MediaElement { Id = 14, Kind = MediaKind.Audio, X = 400, Y = 450, Width = 48, Height = 48, Data = Encoding.ASCII.GetBytes("fake mp3"), ContentType = "audio/mpeg", FileName = "sonido.mp3", Poster = Png };
        var g1 = SlideFactory.Shape(ShapeGeometry.Ellipse, 700, 30, 60, 60);
        g1.Id = 16;
        var g2 = SlideFactory.Shape(ShapeGeometry.Rectangle, 780, 50, 80, 40);
        g2.Id = 17;
        var group = new GroupElement { Id = 15, Children = { g1, g2 } };
        group.FitToChildren();
        s3.Elements.AddRange(new SlideElement[] { pic, table, chart, video, audio, group });
        s3.Transition = new SlideTransition { Kind = TransitionKind.Fade, DurationMs = 500 };
        p.Slides.Add(s3);
        return p;
    }

    private void AssertValid(byte[] bytes)
    {
        using var ms = new MemoryStream(bytes);
        using var doc = PresentationDocument.Open(ms, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).ToList();
        foreach (var err in errors) _output.WriteLine($"{err.Part?.Uri} {err.Path?.XPath}: {err.Description}");
        Assert.Empty(errors);
    }

    [Fact]
    public void Archivo_completo_cumple_el_esquema_de_Office()
    {
        AssertValid(PptxWriter.ToBytes(BuildRich()));
    }

    [Fact]
    public void Plantilla_potx_cumple_el_esquema()
    {
        var bytes = PptxWriter.ToBytes(SlidesTemplates.Create("slides.negocio"), asTemplate: true);
        AssertValid(bytes);
        using var ms = new MemoryStream(bytes);
        using var doc = PresentationDocument.Open(ms, false);
        Assert.Equal(PresentationDocumentType.Template, doc.DocumentType);
    }

    [Fact]
    public void Todos_los_temas_y_disenos_cumplen_el_esquema()
    {
        foreach (var theme in SlideThemes.All)
        {
            var p = new Presentation { Theme = theme };
            foreach (var (layout, _) in SlideFactory.Layouts) p.Slides.Add(SlideFactory.Create(p, layout));
            var bytes = PptxWriter.ToBytes(p);
            AssertValid(bytes);
            var back = PptxReader.Read(bytes);
            Assert.Equal(theme, back.Theme);
            Assert.Equal(SlideFactory.Layouts.Select(l => l.Layout), back.Slides.Select(s => s.Layout));
        }
    }

    [Fact]
    public void Ida_y_vuelta_conserva_texto_formato_y_notas()
    {
        var back = PptxReader.Read(PptxWriter.ToBytes(BuildRich()));
        Assert.Equal(3, back.Slides.Count);
        Assert.Equal(SlideThemes.Oceano, back.Theme);
        Assert.Equal("Título «principal»", back.Slides[0].TitleText);
        Assert.Equal("Primera línea de notas\nSegunda línea", back.Slides[0].Notes);

        var s2 = back.Slides[1];
        Assert.True(s2.Hidden);
        Assert.Equal("#102030", s2.Background);
        var body = s2.Elements.OfType<ShapeElement>().First(e => e.Role == PlaceholderRole.Body);
        var p0 = body.Text.Paragraphs[0];
        Assert.Equal(BulletKind.Bullet, p0.Bullet);
        Assert.True(p0.Runs[0].Bold);
        Assert.Null(p0.Runs[0].Size); // tamaño predeterminado del cuerpo
        Assert.Null(p0.Runs[0].Color);
        var red = p0.Runs[1];
        Assert.True(red.Italic);
        Assert.Equal("#FF0000", red.Color);
        Assert.Equal(30, red.Size);
        Assert.Equal("Georgia", red.Font);
        var p1 = body.Text.Paragraphs[1];
        Assert.Equal(BulletKind.Number, p1.Bullet);
        Assert.Equal(1, p1.Level);
        Assert.Equal("Número\vcon salto", p1.PlainText);
        Assert.True(p1.Runs[0].Underline);
        var p2 = body.Text.Paragraphs[2];
        Assert.Equal(TextAlign.Right, p2.Align);
        Assert.Equal(1.5, p2.LineSpacing, 3);
        Assert.Equal(12, p2.SpaceBefore, 3);
        Assert.Equal("accent2", p2.Runs[0].Color);
        Assert.True(p2.Runs[0].Strike);

        var star = s2.Elements.OfType<ShapeElement>().First(e => e.Geometry == ShapeGeometry.Star5);
        Assert.Equal(30, star.Rotation, 2);
        Assert.Equal("accent1", star.Fill);
        Assert.Equal("#00FF00", star.LineColor);
        Assert.Equal(3, star.LineWidth, 2);
        Assert.Equal("¡Hola!", star.Text.PlainText);
        Assert.Null(star.Text.Paragraphs[0].Runs[0].Color); // blanco predeterminado dentro de la forma
        Assert.Contains(s2.Elements, e => e is ShapeElement { Geometry: ShapeGeometry.Arrow });
    }

    [Fact]
    public void Ida_y_vuelta_conserva_transiciones_y_animaciones()
    {
        var original = BuildRich();
        var back = PptxReader.Read(PptxWriter.ToBytes(original));
        var t = back.Slides[0].Transition;
        Assert.Equal(TransitionKind.Push, t.Kind);
        Assert.Equal(TransitionDirection.Up, t.Direction);
        Assert.Equal(4000, t.AdvanceAfterMs);
        Assert.Equal(1000, t.DurationMs);
        Assert.Equal(TransitionKind.Fade, back.Slides[2].Transition.Kind);
        Assert.Equal(TransitionKind.None, SlideFactory.Create(original, SlideLayout.Blank).Transition.Kind);

        var anims = back.Slides[1].Animations;
        Assert.Equal(3, anims.Count);
        Assert.Equal((AnimationEffect.FlyIn, AnimationTrigger.OnClick, 800.0), (anims[0].Effect, anims[0].Trigger, anims[0].DurationMs));
        Assert.Equal((AnimationEffect.Zoom, AnimationTrigger.WithPrevious, 250.0), (anims[1].Effect, anims[1].Trigger, anims[1].DelayMs));
        Assert.Equal((AnimationEffect.Wipe, AnimationTrigger.AfterPrevious), (anims[2].Effect, anims[2].Trigger));
        Assert.Equal(original.Slides[1].Animations.Select(a => a.ElementId), anims.Select(a => a.ElementId));
    }

    [Fact]
    public void Ida_y_vuelta_conserva_imagen_tabla_grafico_multimedia_y_grupo()
    {
        var back = PptxReader.Read(PptxWriter.ToBytes(BuildRich())).Slides[2];
        var pic = back.Elements.OfType<PictureElement>().Single();
        Assert.Equal(Png, pic.Data);
        Assert.Equal("Logo", pic.Description);
        Assert.Equal((10.0, 20.0, 100.0, 80.0), (pic.X, pic.Y, pic.Width, pic.Height));

        var table = back.Elements.OfType<TableElement>().Single();
        Assert.Equal((3, 2), (table.RowCount, table.ColumnCount));
        Assert.Equal("Encabezado", table.Rows[0][0].Text.PlainText);
        Assert.False(table.Rows[0][0].Text.AllRuns.First().Bold); // la negrita del encabezado es del estilo
        Assert.Equal("RD$ 1,500", table.Rows[1][1].Text.PlainText);
        Assert.Equal(TextAlign.Right, table.Rows[1][1].Text.Paragraphs[0].Align);
        Assert.Null(table.Rows[0][1].Fill);
        Assert.Null(table.Rows[1][0].Fill);
        Assert.Equal("#FFFF00", table.Rows[2][0].Fill);
        Assert.Equal(400, table.Width, 1);

        var chart = back.Elements.OfType<ChartElement>().Single();
        Assert.Equal(ChartKind.Line, chart.Kind);
        Assert.Equal("Ventas por trimestre", chart.Title);
        Assert.Equal(new[] { "T1", "T2", "T3", "T4" }, chart.Categories);
        Assert.Equal(new[] { "2025", "2026" }, chart.Series.Select(s => s.Name));
        Assert.Equal(new double?[] { 135, 170, 182, 215 }, chart.Series[1].Values);

        var media = back.Elements.OfType<MediaElement>().ToList();
        Assert.Equal(2, media.Count);
        var video = media.Single(m => m.Kind == MediaKind.Video);
        Assert.Equal("fake mp4 data", Encoding.ASCII.GetString(video.Data));
        Assert.Equal("video/mp4", video.ContentType);
        Assert.Equal("clip.mp4", video.FileName);
        Assert.Equal(Png, video.Poster);
        Assert.Equal("audio/mpeg", media.Single(m => m.Kind == MediaKind.Audio).ContentType);

        var group = back.Elements.OfType<GroupElement>().Single();
        Assert.Equal(2, group.Children.Count);
        Assert.Equal((700.0, 30.0, 160.0, 60.0), (group.X, group.Y, group.Width, group.Height));
        Assert.Equal(ShapeGeometry.Ellipse, ((ShapeElement)group.Children[0]).Geometry);
    }

    [Fact]
    public void El_grafico_incluye_su_libro_de_Excel_para_editar_los_datos()
    {
        using var ms = new MemoryStream(PptxWriter.ToBytes(BuildRich()));
        using var doc = PresentationDocument.Open(ms, false);
        var chartPart = doc.PresentationPart!.SlideParts.SelectMany(s => s.ChartParts).Single();
        var embedded = chartPart.EmbeddedPackagePart;
        Assert.NotNull(embedded);
        using var stream = embedded!.GetStream();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        var wb = Calc.Engine.IO.XlsxReader.Read(copy.ToArray());
        Assert.Equal(215.0, wb.Sheets[0].ValueAt(CellRef.Parse("C5")));
        Assert.Equal("2026", wb.Sheets[0].ValueAt(CellRef.Parse("C1")));
    }

    [Fact]
    public void Marcador_sin_posicion_hereda_la_del_diseno()
    {
        var p = new Presentation();
        var slide = SlideFactory.Create(p, SlideLayout.TitleAndContent);
        slide.TitleShape!.Text = TextBody.Of("Heredado");
        p.Slides.Add(slide);
        var bytes = RewriteSlide(PptxWriter.ToBytes(p), xml =>
        {
            // Como hace PowerPoint: el marcador del título no repite posición ni tamaño de letra.
            var start = xml.IndexOf("<p:spPr>", StringComparison.Ordinal);
            var end = xml.IndexOf("</p:spPr>", start, StringComparison.Ordinal) + "</p:spPr>".Length;
            xml = xml[..start] + "<p:spPr/>" + xml[end..];
            return xml.Replace(" sz=\"4000\"", "");
        });
        var back = PptxReader.Read(bytes).Slides[0];
        var title = back.TitleShape!;
        Assert.Equal("Heredado", title.Text.PlainText);
        Assert.Equal((66.0, 30.0, 828.0, 96.0), (title.X, title.Y, title.Width, title.Height));
        Assert.Null(title.Text.Paragraphs[0].Runs[0].Size); // 40 pt heredado del patrón = predeterminado
    }

    [Fact]
    public void Archivo_danado_produce_error_claro()
    {
        Assert.ThrowsAny<Exception>(() => PptxReader.Read(Encoding.UTF8.GetBytes("esto no es un pptx")));
    }

    private static byte[] RewriteSlide(byte[] pptx, Func<string, string> edit)
    {
        using var ms = new MemoryStream();
        ms.Write(pptx);
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.Entries.First(e => e.FullName.StartsWith("ppt/slides/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal));
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            var name = entry.FullName;
            entry.Delete();
            var replacement = zip.CreateEntry(name);
            using var writer = new StreamWriter(replacement.Open(), new UTF8Encoding(false));
            writer.Write(edit(xml));
        }
        return ms.ToArray();
    }
}
