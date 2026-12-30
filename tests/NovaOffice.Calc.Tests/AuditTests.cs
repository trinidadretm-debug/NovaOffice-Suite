using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.IO;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace NovaOffice.Calc.Tests;

/// <summary>Fallos encontrados en la auditoría de diciembre de 2026 y funciones añadidas a raíz de ella.</summary>
public class AuditTests
{
    private readonly Workbook _wb = Workbook.CreateBlank();
    private Worksheet Sheet => _wb.Sheets[0];
    private static CellRef R(string a) => CellRef.Parse(a);
    private void Set(string cell, string text) => Assert.Null(_wb.Engine.SetInput(Sheet, R(cell), text));
    private object? Value(string cell) => Sheet.ValueAt(R(cell));
    private object? Eval(string formula) => _wb.Engine.EvaluateFormula(Sheet, R("Z99"), formula);

    /// <summary>Guarda el libro, cambia el XML como lo haría Excel y lo vuelve a abrir.</summary>
    private Workbook Reopen(Action<S.Worksheet, WorkbookPart>? edit = null)
    {
        using var ms = new MemoryStream();
        ms.Write(XlsxWriter.ToBytes(_wb));
        if (edit is not null)
            using (var doc = SpreadsheetDocument.Open(ms, true))
            {
                var part = doc.WorkbookPart!;
                var sheet = part.WorksheetParts.First().Worksheet!;
                edit(sheet, part);
                sheet.Save();
                part.Workbook!.Save();
            }
        return XlsxReader.Read(ms.ToArray());
    }

    private static void AssertValid(Workbook wb)
    {
        using var ms = new MemoryStream(XlsxWriter.ToBytes(wb));
        using var doc = SpreadsheetDocument.Open(ms, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).Select(e => $"{e.Path?.XPath}: {e.Description}"));
    }

    [Fact]
    public void Lo_que_depende_de_una_funcion_volatil_se_actualiza_con_ella()
    {
        Set("A1", "=ALEATORIO()");
        Set("B1", "=A1*2");
        Set("C1", "=B1+1");
        Set("F9", "5");
        Assert.Equal((double)Value("A1")! * 2, Value("B1"));
        Assert.Equal((double)Value("B1")! + 1, Value("C1"));
    }

    [Theory]
    [InlineData("=REDONDEAR(1.005,2)", 1.01)]
    [InlineData("=REDONDEAR(1.015,2)", 1.02)]
    [InlineData("=REDONDEAR(2.675,2)", 2.68)]
    [InlineData("=REDONDEAR(-1.005,2)", -1.01)]
    [InlineData("=REDONDEAR(1250,-2)", 1300)]
    [InlineData("=REDONDEAR(5,-3)", 0)]
    [InlineData("=REDONDEAR(1E+20,2)", 1e20)]
    [InlineData("=REDONDEAR(0.1+0.2,16)", 0.1 + 0.2)]
    public void Redondear_como_Excel(string formula, double expected) => Assert.Equal(expected, (double)Eval(formula)!, 12);

    [Fact]
    public void El_formato_muestra_el_mismo_redondeo() => Assert.Equal("1.01", NumberFormatter.Format(1.005, "0.00").Text);

    [Fact]
    public void Subtotales_omite_filas_filtradas_y_otros_subtotales()
    {
        Set("A1", "Monto"); Set("A2", "10"); Set("A3", "20"); Set("A4", "=SUBTOTALES(9,A2:A3)"); Set("A5", "5");
        Set("C1", "=SUBTOTALES(9,A2:A5)");
        Set("C2", "=SUBTOTALES(109,A2:A5)");
        Assert.Equal(35d, Value("C1"));

        Sheet.HiddenRows.Add(4); // oculta a mano: sólo la omite 109
        Sheet.Filter = new AutoFilter(RangeRef.Parse("A1:A3"));
        Sheet.Filter.HiddenValues[0] = new HashSet<string> { "20" };
        SheetOps.ApplyFilter(Sheet, _wb);
        Assert.Equal(15d, Value("C1"));
        Assert.Equal(10d, Value("C2"));
        Assert.Contains(4, Sheet.HiddenRows); // filtrar no muestra lo que se ocultó a mano fuera de la tabla
    }

    [Fact]
    public void Cortar_y_pegar_conserva_las_referencias()
    {
        var other = new Worksheet("Otra");
        _wb.Sheets.Add(other);
        Set("A1", "7"); Set("A2", "3");
        Set("B1", "=A1+1"); Set("B2", "=SUMA(A1:A2)");
        Set("C1", "=A1*B1");
        SheetOps.Paste(_wb, Sheet, SheetOps.Copy(Sheet, RangeRef.Parse("A1:A2"), cut: true), RangeRef.Parse("D5:D6"), SheetOps.PasteMode.All, Sheet);
        Assert.Equal(8d, Value("B1"));
        Assert.Equal(10d, Value("B2"));
        Assert.Equal("=D5+1", CalcEngine.EditText(Sheet.Get(R("B1"))));

        // A otra hoja: la fórmula movida sigue leyendo las celdas de su hoja de origen.
        SheetOps.Paste(_wb, other, SheetOps.Copy(Sheet, RangeRef.Parse("B1:C1"), cut: true), RangeRef.Parse("A1:B1"), SheetOps.PasteMode.All, Sheet);
        Assert.Equal("=Hoja1!D5+1", CalcEngine.EditText(other.Get(R("A1"))));
        Assert.Equal("=Hoja1!D5*A1", CalcEngine.EditText(other.Get(R("B1"))));
        Assert.Equal(56d, other.ValueAt(R("B1")));
    }

    [Fact]
    public void SumarSi_usa_el_tamano_del_rango_de_criterio()
    {
        Set("A1", "1"); Set("A2", "1"); Set("B1", "1"); Set("B2", "2");
        Set("C1", "=SUMAR.SI(A1:A2,1,B1)");
        Set("C2", "=PROMEDIO.SI(A1:A2,1,B1:B1)");
        Assert.Equal(3d, Value("C1"));
        Assert.Equal(1.5, Value("C2"));
        Set("B2", "10");
        Assert.Equal(11d, Value("C1"));
    }

    [Fact]
    public void Una_celda_de_texto_conserva_los_ceros()
    {
        Sheet.Set(R("A1"), new Cell { Style = CellStyle.Default with { NumberFormat = "@" } });
        Set("A1", "00123");
        Assert.Equal("00123", Value("A1"));
        Assert.Equal("00123", CalcEngine.EditText(Sheet.Get(R("A1"))));
    }

    [Theory]
    [InlineData(1.5, "[h]:mm:ss", "36:00:00")]
    [InlineData(2.0, "[h]:mm", "48:00")]
    [InlineData(0.0625, "[mm]:ss", "90:00")]
    [InlineData(0.5, "[Red]hh:mm", "12:00")]
    public void Horas_acumuladas(double value, string format, string expected) => Assert.Equal(expected, NumberFormatter.Format(value, format).Text);

    [Theory]
    [InlineData("lessThan", "10", null, 5, true)]
    [InlineData("lessThan", "10", null, 10, false)]
    [InlineData("lessThanOrEqual", "10", null, 10, true)]
    [InlineData("greaterThan", "10", null, 10, false)]
    [InlineData("equal", "10", null, 9, false)]
    [InlineData("notEqual", "10", null, 9, true)]
    [InlineData("notBetween", "1", "10", 5, false)]
    [InlineData("between", "1", "10", 5, true)]
    [InlineData("lessThan", "$C$1", null, 50, true)]
    [InlineData("lessThan", "$C$1", null, 500, false)]
    public void Validacion_de_Excel_con_su_operador(string op, string first, string? second, double value, bool valid)
    {
        Set("C1", "100");
        var wb = Reopen((sheet, _) =>
        {
            var dv = new S.DataValidation(new S.Formula1(first)) { Type = S.DataValidationValues.Whole, Operator = new EnumValue<S.DataValidationOperatorValues> { InnerText = op }, SequenceOfReferences = new() { InnerText = "A1 B3:B4" } };
            if (second is not null) dv.Append(new S.Formula2(second));
            sheet.InsertAfter(new S.DataValidations(dv), sheet.GetFirstChild<S.SheetData>());
        });
        wb = XlsxReader.Read(XlsxWriter.ToBytes(wb)); // y sigue igual al guardarlo
        Assert.Equal(2, wb.Sheets[0].Validations.Count);
        Assert.Equal(valid, SheetOps.IsValid(wb, wb.Sheets[0], SheetOps.ValidationAt(wb.Sheets[0], R("B4"))!, value));
        AssertValid(wb);
    }

    [Theory]
    [InlineData("greaterThanOrEqual", 10, true)]
    [InlineData("lessThanOrEqual", 10, true)]
    [InlineData("greaterThan", 10, false)]
    [InlineData("notEqual", 10, false)]
    public void Formato_condicional_con_su_operador(string op, double value, bool applies)
    {
        _wb.Engine.SetValue(Sheet, R("B2"), value);
        var wb = Reopen((sheet, _) => sheet.InsertAfter(new S.ConditionalFormatting(
            new S.ConditionalFormattingRule(new S.Formula("10")) { Type = S.ConditionalFormatValues.CellIs, Priority = 1, Operator = new EnumValue<S.ConditionalFormattingOperatorValues> { InnerText = op } })
        { SequenceOfReferences = new() { InnerText = "A1 B1:B5" } }, sheet.GetFirstChild<S.SheetData>()));
        wb = XlsxReader.Read(XlsxWriter.ToBytes(wb));
        Assert.Equal(applies, SheetOps.ConditionalStyle(wb.Sheets[0], R("B2")) is not null);
    }

    [Fact]
    public void Nombres_definidos_se_calculan_y_se_guardan()
    {
        Set("A1", "18"); Set("B1", "100"); Set("B2", "50");
        _wb.Names.Add(new NamedRange("ITBIS", FormulaParser.Parse("Hoja1!$A$1/100")));
        _wb.Names.Add(new NamedRange("Ventas", FormulaParser.Parse("Hoja1!$B$1:$B$2")));
        Set("C1", "=SUMA(Ventas)*ITBIS");
        Assert.Equal(27d, Value("C1"));
        Set("B2", "150");
        Assert.Equal(45d, Value("C1"));
        Assert.Contains("Nombre desconocido", _wb.Engine.SetInput(Sheet, R("C2"), "=NoExiste+1"));

        SheetOps.RenameSheet(_wb, Sheet, "Mis ventas");
        SheetOps.ShiftStructure(_wb, Sheet, rows: true, 0, 2);
        AssertValid(_wb);
        var wb = XlsxReader.Read(XlsxWriter.ToBytes(_wb));
        Assert.Equal(45d, wb.Sheets[0].ValueAt(R("C3")));
        Assert.Equal("'Mis ventas'!$B$3:$B$4", FormulaPrinter.Print(wb.FindName("ventas", null)!.Formula, true));
    }

    [Fact]
    public void Lo_que_NovaCalc_no_interpreta_se_guarda_igual()
    {
        Set("A1", "5"); Set("B1", "=A1*2");
        var wb = Reopen((sheet, part) =>
        {
            sheet.Descendants<S.CellFormula>().First().Text = "SUM(Tabla1[Monto])";
            part.Workbook!.InsertAfter(new S.DefinedNames(new S.DefinedName("Hoja1!$1:$2") { Name = "_xlnm.Print_Titles", LocalSheetId = 0 }), part.Workbook.Sheets);
        });
        Assert.Equal(10d, wb.Sheets[0].ValueAt(R("B1")));
        using var doc = SpreadsheetDocument.Open(new MemoryStream(XlsxWriter.ToBytes(wb)), false);
        Assert.Equal("SUM(Tabla1[Monto])", doc.WorkbookPart!.WorksheetParts.First().Worksheet!.Descendants<S.CellFormula>().Single().Text);
        Assert.Equal("Hoja1!$1:$2", doc.WorkbookPart.Workbook!.DefinedNames!.Elements<S.DefinedName>().Single().Text);
    }

    [Fact]
    public void Proteccion_de_hoja_con_contrasena()
    {
        Sheet.Protection = SheetPassword.Create("clave");
        Sheet.Set(R("B2"), new Cell { Style = CellStyle.Default with { Locked = false } });
        AssertValid(_wb);
        var s = Reopen().Sheets[0];
        Assert.True(s.IsProtected);
        Assert.False(s.CanEdit(R("A1")));
        Assert.True(s.CanEdit(R("B2")));
        Assert.True(SheetPassword.Verify(s.Protection!, "clave"));
        Assert.False(SheetPassword.Verify(s.Protection!, "otra"));
        // Resumen antiguo de Excel para «password».
        Assert.True(SheetPassword.Verify(new Dictionary<string, string> { ["password"] = "83AF" }, "password"));
    }

    [Fact]
    public void Fechas_del_calendario_1904()
    {
        Sheet.Set(R("A1"), new Cell { Value = 1d, Style = CellStyle.Default with { NumberFormat = "dd/mm/yyyy" } });
        Sheet.Set(R("A2"), new Cell { Value = 0.5, Style = CellStyle.Default with { NumberFormat = "hh:mm" } });
        var s = Reopen((_, part) => part.Workbook!.WorkbookProperties!.Date1904 = true).Sheets[0];
        Assert.Equal("02/01/1904", SheetOps.DisplayText(s, R("A1")));
        Assert.Equal(0.5, s.ValueAt(R("A2")));
    }

    [Fact]
    public void La_tabla_dinamica_sigue_a_su_origen()
    {
        Set("A1", "Zona"); Set("B1", "Monto"); Set("A2", "Este"); Set("B2", "10");
        SheetOps.BuildPivot(_wb, new PivotDefinition("Hoja1", RangeRef.Parse("A1:B2"), 0, null, 1, Aggregate.Sum, "Dinámica"));
        SheetOps.RenameSheet(_wb, Sheet, "Ventas");
        SheetOps.ShiftStructure(_wb, Sheet, rows: false, 0, 1);
        SheetOps.ShiftStructure(_wb, Sheet, rows: true, 0, 3);
        var pivot = SheetOps.BuildPivot(_wb, _wb.Pivots.Single());
        Assert.Equal("Este", pivot.ValueAt(R("A4")));
        Assert.Equal(10d, pivot.ValueAt(R("B4")));
    }

    [Fact]
    public void Filtrar_unicos_ordenar_y_secuencia_se_desbordan()
    {
        Set("A1", "Este"); Set("A2", "Sur"); Set("A3", "Este"); Set("A4", "Norte");
        Set("B1", "10"); Set("B2", "20"); Set("B3", "30"); Set("B4", "5");
        Set("D1", "=UNICOS(A1:A4)");
        Set("F1", "=FILTRAR(A1:B4,B1:B4>=20,\"nada\")");
        Set("I1", "=SUMA(G1:G9)");
        Assert.Equal(new object?[] { "Este", "Sur", "Norte", null }, new[] { Value("D1"), Value("D2"), Value("D3"), Value("D4") });
        Assert.Equal(new object?[] { "Sur", 20d, "Este", 30d }, new[] { Value("F1"), Value("G1"), Value("F2"), Value("G2") });
        Assert.Equal(50d, Value("I1"));

        Set("B4", "25"); // el resultado crece
        Assert.Equal("Norte", Value("F3"));
        Assert.Equal(75d, Value("I1"));
        Set("B1", "1"); Set("B2", "1"); Set("B3", "1"); Set("B4", "1"); // y se vacía
        Assert.Equal("nada", Value("F1"));
        Assert.Null(Value("F2"));
        Assert.Equal(0d, Value("I1"));

        Set("D2", "ocupada");
        Assert.Equal(CalcError.Spill, Value("D1"));
        Assert.Equal("ocupada", Value("D2"));
        Set("D2", "");
        Assert.Equal("Sur", Value("D2"));

        Set("K1", "=ORDENAR(A1:A4,1,-1)");
        Assert.Equal("Sur", Value("K1"));
        Set("L1", "=SECUENCIA(2,2,10,5)");
        Assert.Equal(25d, Value("M2"));
        Set("L1", "x");
        Assert.Null(Value("M2"));

        AssertValid(_wb);
        var s = Reopen().Sheets[0];
        Assert.Equal("Norte", s.ValueAt(R("D3")));
        Assert.False(s.Get(R("D3"))!.HasFormula);
        Assert.Equal("=UNICOS(A1:A4)", CalcEngine.EditText(s.Get(R("D1"))));
    }

    [Fact]
    public void Buscar_objetivo()
    {
        Set("A1", "1000"); Set("B1", "=A1*1.18");
        Assert.Equal(2000 / 1.18, SheetOps.GoalSeek(_wb, Sheet, R("B1"), 2000, R("A1"))!.Value, 6);
        Set("A2", "0"); Set("B2", "=A2^3-A2");
        Assert.NotNull(SheetOps.GoalSeek(_wb, Sheet, R("B2"), 6, R("A2")));
        Assert.Equal(2, (double)Value("A2")!, 6);
        Set("A3", "3"); Set("B3", "=A3^2");
        Assert.Null(SheetOps.GoalSeek(_wb, Sheet, R("B3"), -1, R("A3")));
        Assert.Equal(3d, Value("A3"));
    }

    [Fact]
    public void Minigraficos_imagenes_y_area_de_impresion_van_y_vuelven()
    {
        var png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        Set("A1", "1"); Set("B1", "2");
        Sheet.Sparklines.Add(new Sparkline(R("C1"), RangeRef.Parse("A1:B1"), SparklineKind.Column, "#0070C0"));
        Sheet.Pictures.Add(new SheetPicture(png, "image/png", 100, 50, 60, 40));
        Sheet.Charts.Add(new ChartModel { Data = RangeRef.Parse("A1:B1") });
        Sheet.PrintArea = RangeRef.Parse("A1:C5");
        AssertValid(_wb);
        var s = Reopen().Sheets[0];
        Assert.Equal(Sheet.Sparklines, s.Sparklines);
        var picture = Assert.Single(s.Pictures);
        Assert.Equal(png, picture.Bytes);
        Assert.Equal((100d, 50d, 60d, 40d), (picture.Left, picture.Top, picture.Width, picture.Height));
        Assert.Single(s.Charts);
        Assert.Equal(RangeRef.Parse("A1:C5"), s.PrintArea);
    }

    [Fact]
    public void Argumentos_absurdos_no_agotan_la_memoria()
    {
        Assert.Equal(CalcError.Value, Eval("=REPETIR(\"abc\",2000000000)"));
        Assert.Equal(CalcError.Num, Eval("=PAGO.INT.ENTRE(0.01,12,1000,1,2000000000,0)"));
    }
}
