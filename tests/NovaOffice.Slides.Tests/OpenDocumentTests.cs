using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Slides.Tests;

public class OpenDocumentTests
{
    [Fact]
    public void Abre_una_presentacion_de_LibreOffice()
    {
        var p = OdpReader.Read(ForeignFile.Odp());
        Assert.Equal((720d, 540d), (p.SlideWidth, p.SlideHeight));
        var s = Assert.Single(p.Slides);
        Assert.Equal("#112233", s.Background);
        Assert.Equal("Para el orador", s.Notes);
        Assert.Equal(SlideLayout.TitleAndContent, s.Layout);
        var title = s.Elements.OfType<ShapeElement>().Single(e => e.Role == PlaceholderRole.Title);
        Assert.Equal("El título", title.Text.PlainText);
        Assert.True(title.Text.Paragraphs[0].Runs[0].Bold);
        Assert.Equal("#FFFFFF", title.Text.Paragraphs[0].Runs[0].Color);
        Assert.Equal(72, title.X, 1);
        var body = s.Elements.OfType<ShapeElement>().Single(e => e.Role == PlaceholderRole.Body);
        Assert.Equal(new[] { (0, BulletKind.Bullet), (1, BulletKind.Bullet) }, body.Text.Paragraphs.Select(x => (x.Level, x.Bullet)));

        // Girada 90° a la izquierda sobre su esquina (3in, 4in): ocupa de x=216 a 288 y de y=144 a 288.
        var shape = s.Elements.OfType<ShapeElement>().Single(e => e.Geometry == ShapeGeometry.Ellipse);
        Assert.Equal(270, shape.Rotation, 1);
        Assert.Equal((252d, 216d), (Math.Round(shape.X + shape.Width / 2), Math.Round(shape.Y + shape.Height / 2)));
        Assert.Equal("#00AA00", shape.Fill);
        Assert.Null(shape.LineColor);
        Assert.Single(s.Elements.OfType<PictureElement>());
        var table = Assert.Single(s.Elements.OfType<TableElement>());
        Assert.Equal("c2", table.Rows[0][1].Text.PlainText);
        Assert.Equal(288, table.ColumnWidths.Sum(), 1);

        var again = PptxReader.Read(PptxWriter.ToBytes(p));
        Assert.Equal(s.Elements.Count, again.Slides[0].Elements.Count);
    }

    [Fact]
    public void Las_presentaciones_dañadas_fallan_con_un_error_claro()
    {
        var problems = PackageFuzz.Run(ForeignFile.Odp(), 250, b => OdpReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(15)));
    }
}
