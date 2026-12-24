using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Calc.Tests;

public class RobustnessTests
{
    [Fact]
    public void LongDependencyChainDoesNotOverflowTheStack()
    {
        // A1 = A2+1, A2 = A3+1 …: evaluar A1 obliga a bajar toda la cadena.
        const int n = 30_000;
        var wb = Workbook.CreateBlank();
        var sheet = wb.Sheets[0];
        for (var r = 0; r < n - 1; r++) wb.Engine.SetFormula(sheet, new CellRef(r, 0), FormulaParser.Parse($"=A{r + 2}+1"), recalc: false);
        wb.Engine.SetValue(sheet, new CellRef(n - 1, 0), 1d, recalc: false);
        wb.Engine.RecalculateAll();
        Assert.Equal((double)n, sheet.Get(new CellRef(0, 0))!.Value);
    }

    [Theory]
    [InlineData("(", "1", ")", 50_000)]
    [InlineData("-", "1", "", 50_000)]
    [InlineData("SUM(", "1", ")", 50_000)]
    [InlineData("1+", "1", "", 50_000)]
    [InlineData("1^", "1", "", 50_000)]
    [InlineData("1&", "1", "", 50_000)]
    public void HugeFormulasAreRejectedOrCalculatedButNeverCrash(string open, string middle, string close, int depth)
    {
        var wb = Workbook.CreateBlank();
        var text = "=" + string.Concat(Enumerable.Repeat(open, depth)) + middle + string.Concat(Enumerable.Repeat(close, depth));
        wb.Engine.SetInput(wb.Sheets[0], new CellRef(0, 0), text);
        CalcEngine.EditText(wb.Sheets[0].Get(new CellRef(0, 0)));
    }

    [Fact]
    public void LargeFontsGrowTheirRowButExplicitHeightsWin()
    {
        var sheet = Workbook.CreateBlank().Sheets[0];
        sheet.RowHeights[1] = 10;
        var big = CellStyle.Default with { FontSize = 18 };
        sheet.Set(new CellRef(0, 0), new Cell { Value = "Título", Style = big });
        sheet.Set(new CellRef(1, 0), new Cell { Value = "x", Style = big });
        Assert.True(sheet.RowHeight(0) >= 18 * 96 / 72.0);
        Assert.Equal(10, sheet.RowHeight(1));
        Assert.Equal(Worksheet.DefaultRowHeight, sheet.RowHeight(2));
    }

    [Theory]
    [InlineData("calc.factura")]
    [InlineData("calc.presupuesto-familiar")]
    public void DamagedWorkbooksFailCleanly(string template)
    {
        var problems = PackageFuzz.Run(XlsxWriter.ToBytes(CalcTemplates.Create(template)), 250, b => XlsxReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(25)) + $"\n{problems.Count} en total");
    }
}
