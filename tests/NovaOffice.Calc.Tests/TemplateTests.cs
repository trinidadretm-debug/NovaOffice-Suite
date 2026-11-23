using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Calc;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;

namespace NovaOffice.Calc.Tests;

public class TemplateTests
{
    [Theory]
    [InlineData("calc.factura")]
    [InlineData("calc.presupuesto")]
    [InlineData("calc.calendario")]
    [InlineData("calc.presupuesto-familiar")]
    public void Plantillas_calculan_sin_errores_y_generan_xlsx_valido(string id)
    {
        var wb = CalcTemplates.Create(id);
        foreach (var sheet in wb.Sheets)
            Assert.DoesNotContain(sheet.Cells, kv => kv.Value.Value is CalcError);
        var bytes = XlsxWriter.ToBytes(wb);
        using var ms = new MemoryStream(bytes);
        using var doc = SpreadsheetDocument.Open(ms, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc));
        var reopened = XlsxReader.Read(bytes);
        Assert.Equal(wb.Sheets[0].CellCount, reopened.Sheets[0].CellCount);
    }

    [Fact]
    public void Factura_calcula_ITBIS_y_total()
    {
        var wb = CalcTemplates.Create("calc.factura");
        var s = wb.Sheets[0];
        Assert.Equal(32850.0, s.ValueAt(CellRef.Parse("E20")));
        Assert.Equal(32850.0 * 0.18, (double)s.ValueAt(CellRef.Parse("E21"))!, 6);
        Assert.Equal(32850.0 * 1.18, (double)s.ValueAt(CellRef.Parse("E22"))!, 6);
        Assert.Equal("RD$38,763.00", SheetOps.DisplayText(s, CellRef.Parse("E22")));
    }
}
