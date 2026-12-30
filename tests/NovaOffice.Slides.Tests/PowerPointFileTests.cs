using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Slides.Tests;

public class PowerPointFileTests
{
    [Fact]
    public void Una_presentacion_de_PowerPoint_se_abre_y_se_guarda_sin_cambios()
    {
        var first = PptxReader.Read(ForeignFile.Pptx());
        Check(first);
        Check(PptxReader.Read(PptxWriter.ToBytes(first)));
    }

    private static void Check(Presentation p)
    {
        Assert.Equal((960d, 540d), (p.SlideWidth, p.SlideHeight));
        var shapes = Assert.Single(p.Slides).Elements.Cast<ShapeElement>().ToList();
        Assert.Equal(2, shapes.Count);
        Assert.Equal((PlaceholderRole.Title, "Ventas 2024"), (shapes[0].Role, shapes[0].Text.PlainText));
        Assert.Equal(new[] { false, true }, shapes[0].Text.Paragraphs[0].Runs.Select(r => r.Bold));
        // La posición no está en la diapositiva: se hereda del patrón a través del diseño.
        Assert.Equal(66, shapes[0].X, 1);
        Assert.Equal(828, shapes[0].Width, 1);
        Assert.Equal(143.75, shapes[1].Y, 1);
        Assert.Equal(new[] { 0, 1 }, shapes[1].Text.Paragraphs.Select(x => x.Level));
        Assert.All(shapes[1].Text.Paragraphs, x => Assert.Equal(BulletKind.Bullet, x.Bullet));
        Assert.Equal("#C00000", shapes[1].Text.Paragraphs[1].Runs[0].Color);
    }
}
