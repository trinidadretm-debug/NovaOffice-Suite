using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Core.Storage;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Calc.Tests;

public class OpenDocumentTests
{
    [Fact]
    public void Abre_una_hoja_de_LibreOffice()
    {
        var wb = OdsReader.Read(ForeignFile.Ods());
        Assert.Equal(new[] { "Datos", "Otra hoja" }, wb.Sheets.Select(s => s.Name));
        Assert.Equal("Muestra", wb.Title);
        var s = wb.Sheets[0];
        Cell At(string a) => s.Get(CellRef.Parse(a))!;
        Assert.Equal(1234.5, At("A1").Value);
        Assert.Equal("#,##0.00", At("A1").Style.NumberFormat);
        Assert.True(At("A1").Style.Bold);
        Assert.Equal("#FFFF00", At("A1").Style.Fill);
        Assert.Equal("#FF0000", At("A1").Style.BorderColor);
        Assert.Equal("uno\ndos", At("C1").Value);
        Assert.Equal(45351d, At("D1").Value);
        Assert.Equal(192, s.ColumnWidth(0));
        Assert.Equal((1234.5 + 10) * 2, At("A4").Value);
        Assert.Equal("a;[b]", At("B4").Value);
        // Una función que NovaCalc no conoce conserva el último resultado.
        Assert.IsType<RawNode>(At("C4").Formula);
        Assert.Equal(7d, At("C4").Value);
        Assert.Equal(RangeRef.Parse("D4:E5"), Assert.Single(s.Merges));
        Assert.Equal("0.00%", At("D4").Style.NumberFormat);
    }

    [Theory]
    [InlineData("of:=[.$A$1]+[$Hoja2.B2]", "$A$1+Hoja2!B2")]
    [InlineData("of:=SUM([.A:.A];[.1:.2])", "SUM(A:A,1:2)")]
    [InlineData("oooc:=[.A1]&\"x;y\"\"[z]\"", "A1&\"x;y\"\"[z]\"")]
    [InlineData("of:=['a.b]c'.A1]", "'a.b]c'!A1")]
    [InlineData("of:=[.#REF!]+1", "#REF!+1")]
    public void Traduce_las_formulas(string source, string expected) => Assert.Equal(expected, OdsReader.ToExcel(source));

    [Fact]
    public void Las_hojas_dañadas_fallan_con_un_error_claro()
    {
        var problems = PackageFuzz.Run(ForeignFile.Ods(), 250, b => OdsReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(15)));
    }

    [Theory]
    [InlineData("calc.factura")]
    [InlineData("calc.presupuesto-familiar")]
    public void Lo_que_guarda_NovaCalc_no_da_avisos_de_perdida(string template) =>
        Assert.Empty(OfficeLossScanner.Scan(new MemoryStream(XlsxWriter.ToBytes(CalcTemplates.Create(template))), ".xlsx"));
}
