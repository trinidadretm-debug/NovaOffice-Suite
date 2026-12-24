using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Slides.Tests;

public class RobustnessTests
{
    [Fact]
    public void DamagedPresentationsFailCleanly()
    {
        var problems = PackageFuzz.Run(PptxWriter.ToBytes(SlidesTemplates.Create("slides.negocio")), 250, b => PptxReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(25)) + $"\n{problems.Count} en total");
    }
}
