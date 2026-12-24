using NovaOffice.Tests.Shared;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Templates;

namespace NovaOffice.Writer.Tests;

public class RobustnessTests
{
    [Theory]
    [InlineData("writer.contrato")]
    [InlineData("writer.curriculum")]
    public void DamagedDocumentsFailCleanly(string template) => Sta.Run(() =>
    {
        var problems = PackageFuzz.Run(DocxWriter.ToBytes(WriterTemplates.Create(template)), 250, b => DocxReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(25)) + $"\n{problems.Count} en total");
    });
}
