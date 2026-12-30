using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Tests.Shared;

namespace NovaOffice.Calc.Tests;

public class ExcelFileTests
{
    [Fact]
    public void Un_libro_de_Excel_se_abre_y_se_guarda_sin_cambios()
    {
        var first = XlsxReader.Read(ForeignFile.Xlsx());
        Check(first);
        Check(XlsxReader.Read(XlsxWriter.ToBytes(first)));
    }

    private static void Check(Workbook wb)
    {
        var s = Assert.Single(wb.Sheets);
        Cell At(string a) => s.Get(CellRef.Parse(a))!;
        Assert.Equal("Año 2024", s.Name);
        Assert.Equal(1, s.FreezeRows);
        Assert.Equal("Tasa", At("A1").Value);
        Assert.Equal("Con formato", At("C1").Value);
        Assert.Equal(0.21, At("B1").Value);
        Assert.True(NumberFormatter.IsDateFormat(At("D1").Style.NumberFormat));
        Assert.Equal(45351d, At("D1").Value);
        Assert.Equal(true, At("C3").Value);
        Assert.Equal(new object?[] { 121d, 242d, 363d }, new[] { At("B2").Value, At("B3").Value, At("B4").Value }.Select(v => (object?)Math.Round((double)v!, 9)));
        Assert.Equal("A3*(1+Tasa)", FormulaPrinter.PrintForFile(At("B3").Formula!));
        Assert.Equal(-1d, At("D4").Value);
        // Una función que NovaCalc no conoce conserva su texto y su resultado.
        Assert.Equal("_xlfn.FUNCION.NUEVA(A4)", Assert.IsType<RawNode>(At("C4").Formula).Text);
        Assert.Equal("_xlfn._xlws.OTRA.NUEVA(A4)", Assert.IsType<RawNode>(At("E4").Formula).Text);
        Assert.Equal(99d, At("C4").Value);
        Assert.True(At("A2").Style.Bold);
        Assert.Equal("#FF0000", At("A2").Style.FontColor);
        Assert.Contains("€", At("A2").Style.NumberFormat);
        Assert.Equal(RangeRef.Parse("C2:D2"), Assert.Single(s.Merges));
        Assert.Single(wb.Names, n => n.Name == "Tasa");
    }
}
