using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;
using Xunit.Abstractions;

namespace NovaOffice.Calc.Tests;

public class XlsxAndOpsTests
{
    private readonly ITestOutputHelper _output;

    public XlsxAndOpsTests(ITestOutputHelper output) => _output = output;

    private static Workbook BuildRich()
    {
        var wb = Workbook.CreateBlank();
        var s = wb.Sheets[0];
        var e = wb.Engine;
        void Set(string c, string v) => Assert.Null(e.SetInput(s, CellRef.Parse(c), v));
        Set("A1", "Producto"); Set("B1", "Cantidad"); Set("C1", "Precio"); Set("D1", "Total");
        Set("A2", "Inversor"); Set("B2", "2"); Set("C2", "RD$12,500"); Set("D2", "=B2*C2");
        Set("A3", "Batería"); Set("B3", "4"); Set("C3", "RD$8,900.50"); Set("D3", "=B3*C3");
        Set("A4", "Cable"); Set("B4", "10"); Set("C4", "RD$150"); Set("D4", "=B4*C4");
        Set("A5", "Total"); Set("D5", "=SUMA(D2:D4)");
        Set("E2", "21/11/2026"); Set("F2", "15%"); Set("G2", "=SI.ERROR(BUSCARX(\"Cable\",A2:A4,D2:D4),0)");
        Set("H2", "VERDADERO"); Set("H3", "=1/0");
        s.Set(CellRef.Parse("A1"), s.Get(CellRef.Parse("A1"))!.Also(c => c.Style = c.Style with { Bold = true, Fill = "#DDEBF7", HAlign = HAlign.Center, Borders = Borders.All }));
        s.ColumnWidths[0] = 140;
        s.RowHeights[0] = 30;
        s.Merges.Add(RangeRef.Parse("A7:C7"));
        Set("A7", "Presupuesto de reparación");
        s.FreezeRows = 1;
        s.Filter = new AutoFilter(RangeRef.Parse("A1:D4"));
        s.ConditionalFormats.Add(new ConditionalFormat(RangeRef.Parse("D2:D4"), ConditionKind.GreaterThan, 10000));
        s.ConditionalFormats.Add(new ConditionalFormat(RangeRef.Parse("B2:B4"), ConditionKind.ColorScale));
        s.ConditionalFormats.Add(new ConditionalFormat(RangeRef.Parse("A2:A4"), ConditionKind.TextContains, Text: "Bat"));
        s.Validations.Add(new DataValidation(RangeRef.Parse("I2:I10"), ValidationKind.List, "Pendiente,Pagado,Anulado"));
        s.Validations.Add(new DataValidation(RangeRef.Parse("B2:B4"), ValidationKind.WholeNumber, Min: 0, Max: 100));
        foreach (var kind in Enum.GetValues<ChartKind>())
            s.Charts.Add(new ChartModel { Kind = kind, Data = RangeRef.Parse("A1:B4"), Title = kind.ToString(), Left = 500, Top = 20 + 300 * (int)kind });
        var s2 = new Worksheet("Resumen 2026");
        wb.Sheets.Add(s2);
        Assert.Null(e.SetInput(s2, CellRef.Parse("A1"), "=Hoja1!D5*1.18"));
        SheetOps.BuildPivot(wb, new PivotDefinition("Hoja1", RangeRef.Parse("A1:D4"), 0, null, 3, Aggregate.Sum, "Dinámica"));
        return wb;
    }

    [Fact]
    public void Xlsx_generado_es_valido_segun_el_esquema_de_Office()
    {
        var bytes = XlsxWriter.ToBytes(BuildRich());
        using var ms = new MemoryStream(bytes);
        using var doc = SpreadsheetDocument.Open(ms, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).ToList();
        foreach (var err in errors) _output.WriteLine($"{err.Part?.Uri} {err.Path?.XPath}: {err.Description}");
        Assert.Empty(errors);
    }

    [Fact]
    public void Ida_y_vuelta_conserva_datos_formulas_estilos_y_objetos()
    {
        var wb = XlsxReader.Read(XlsxWriter.ToBytes(BuildRich()));
        var s = wb.Sheets[0];
        object? V(string c) => s.ValueAt(CellRef.Parse(c));

        Assert.Equal(3, wb.Sheets.Count);
        Assert.Equal("Resumen 2026", wb.Sheets[1].Name);
        Assert.Equal(25000.0 + 35602.0 + 1500.0, V("D5"));
        Assert.Equal("SUMA(D2:D4)", Engine.Formulas.FormulaPrinter.Print(s.Get(CellRef.Parse("D5"))!.Formula!, true));
        Assert.Equal(1500.0, V("G2"));
        Assert.Equal(true, V("H2"));
        Assert.IsType<CalcError>(V("H3"));
        Assert.Equal(0.15, V("F2"));
        Assert.Equal("0%", s.Get(CellRef.Parse("F2"))!.Style.NumberFormat);
        Assert.Equal("dd/mm/yyyy", s.Get(CellRef.Parse("E2"))!.Style.NumberFormat);
        Assert.Equal("\"RD$\"#,##0.00", s.Get(CellRef.Parse("C3"))!.Style.NumberFormat);
        Assert.Equal((25000.0 + 35602.0 + 1500.0) * 1.18, (double)wb.Sheets[1].ValueAt(CellRef.Parse("A1"))!, 6);

        var a1 = s.Get(CellRef.Parse("A1"))!.Style;
        Assert.True(a1.Bold);
        Assert.Equal("#DDEBF7", a1.Fill);
        Assert.Equal(HAlign.Center, a1.HAlign);
        Assert.Equal(Borders.All, a1.Borders);
        Assert.Equal(140, s.ColumnWidth(0), 0);
        Assert.Equal(30, s.RowHeight(0), 0);
        Assert.Contains(RangeRef.Parse("A7:C7"), s.Merges);
        Assert.Equal(1, s.FreezeRows);
        Assert.Equal(RangeRef.Parse("A1:D4"), s.Filter!.Range);
        Assert.Contains(s.ConditionalFormats, c => c.Kind == ConditionKind.GreaterThan && c.Value1 == 10000);
        Assert.Contains(s.ConditionalFormats, c => c.Kind == ConditionKind.ColorScale);
        Assert.Contains(s.ConditionalFormats, c => c.Kind == ConditionKind.TextContains && c.Text == "Bat");
        Assert.Contains(s.Validations, v => v.Kind == ValidationKind.List && v.ListSource == "Pendiente,Pagado,Anulado");
        Assert.Equal(6, s.Charts.Count);
        Assert.Equal(Enum.GetValues<ChartKind>(), s.Charts.Select(c => c.Kind).ToArray());
        Assert.All(s.Charts, c => Assert.Equal(RangeRef.Parse("A1:B4"), c.Data));
        Assert.Equal("Line", s.Charts.Single(c => c.Kind == ChartKind.Line).Title);
        Assert.Single(wb.Pivots);
        Assert.Equal("Dinámica", wb.Pivots[0].TargetSheet);
    }

    [Fact]
    public void Insertar_y_eliminar_filas_mueve_celdas_y_ajusta_formulas()
    {
        var wb = BuildRich();
        var s = wb.Sheets[0];
        SheetOps.ShiftStructure(wb, s, rows: true, index: 2, count: 1);
        Assert.Equal("Batería", s.ValueAt(CellRef.Parse("A4")));
        Assert.Equal("SUMA(D2:D5)", Engine.Formulas.FormulaPrinter.Print(s.Get(CellRef.Parse("D6"))!.Formula!, true));
        Assert.Equal(62102.0, s.ValueAt(CellRef.Parse("D6")));
        Assert.Equal("Hoja1!D6*1.18", Engine.Formulas.FormulaPrinter.Print(wb.Sheets[1].Get(CellRef.Parse("A1"))!.Formula!, true));
        SheetOps.ShiftStructure(wb, s, rows: true, index: 2, count: -1);
        Assert.Equal(62102.0, s.ValueAt(CellRef.Parse("D5")));
    }

    [Fact]
    public void Ordenar_filtrar_y_rellenar_series()
    {
        var wb = BuildRich();
        var s = wb.Sheets[0];
        SheetOps.Sort(wb, s, RangeRef.Parse("A1:D4"), new[] { new SheetOps.SortKey(3, Descending: true) }, hasHeader: true);
        Assert.Equal("Batería", s.ValueAt(CellRef.Parse("A2")));
        Assert.Equal("=B2*C2", Engine.Formulas.CalcEngine.EditText(s.Get(CellRef.Parse("D2"))));
        Assert.Equal(35602.0, s.ValueAt(CellRef.Parse("D2")));

        s.Filter!.HiddenValues[0] = new HashSet<string> { "Cable" };
        SheetOps.ApplyFilter(s);
        Assert.Single(s.HiddenRows);

        var e = wb.Engine;
        e.SetInput(s, CellRef.Parse("K1"), "Enero");
        SheetOps.FillSeries(wb, s, RangeRef.Parse("K1"), RangeRef.Parse("K1:K4"));
        Assert.Equal("Abril", s.ValueAt(CellRef.Parse("K4")));
        e.SetInput(s, CellRef.Parse("L1"), "5");
        e.SetInput(s, CellRef.Parse("L2"), "10");
        SheetOps.FillSeries(wb, s, RangeRef.Parse("L1:L2"), RangeRef.Parse("L1:L5"));
        Assert.Equal(25.0, s.ValueAt(CellRef.Parse("L5")));
        e.SetInput(s, CellRef.Parse("M1"), "Factura 007");
        SheetOps.FillSeries(wb, s, RangeRef.Parse("M1"), RangeRef.Parse("M1:M3"));
        Assert.Equal("Factura 009", s.ValueAt(CellRef.Parse("M3")));
        e.SetInput(s, CellRef.Parse("N1"), "=K1&\"!\"");
        SheetOps.FillSeries(wb, s, RangeRef.Parse("N1"), RangeRef.Parse("N1:N2"));
        Assert.Equal("Febrero!", s.ValueAt(CellRef.Parse("N2")));
    }

    [Fact]
    public void Copiar_pegar_ajusta_formulas()
    {
        var wb = BuildRich();
        var s = wb.Sheets[0];
        var clip = SheetOps.Copy(s, RangeRef.Parse("D2"));
        SheetOps.Paste(wb, s, clip, RangeRef.Parse("D3:D4"));
        Assert.Equal("=B4*C4", Engine.Formulas.CalcEngine.EditText(s.Get(CellRef.Parse("D4"))));
        var values = SheetOps.Copy(s, RangeRef.Parse("D2:D4"));
        SheetOps.Paste(wb, s, values, RangeRef.Parse("J2"), SheetOps.PasteMode.Values);
        Assert.Null(s.Get(CellRef.Parse("J2"))!.Formula);
        Assert.Equal(25000.0, s.ValueAt(CellRef.Parse("J2")));
    }

    [Fact]
    public void Tabla_dinamica_agrupa_y_totaliza()
    {
        var wb = Workbook.CreateBlank();
        var s = wb.Sheets[0];
        var rows = new[] { ("Mes", "Zona", "Ventas"), ("Ene", "Norte", "100"), ("Ene", "Sur", "50"), ("Feb", "Norte", "70"), ("Ene", "Norte", "30") };
        for (var i = 0; i < rows.Length; i++)
        {
            wb.Engine.SetInput(s, new CellRef(i, 0), rows[i].Item1);
            wb.Engine.SetInput(s, new CellRef(i, 1), rows[i].Item2);
            wb.Engine.SetInput(s, new CellRef(i, 2), rows[i].Item3);
        }
        var pivot = SheetOps.BuildPivot(wb, new PivotDefinition("Hoja1", RangeRef.Parse("A1:C5"), 0, 1, 2, Aggregate.Sum, "Tabla dinámica 1"));
        Assert.Equal("Ene", pivot.ValueAt(CellRef.Parse("A4")));
        Assert.Equal(130.0, pivot.ValueAt(CellRef.Parse("B4")));   // Ene / Norte
        Assert.Equal(50.0, pivot.ValueAt(CellRef.Parse("C4")));    // Ene / Sur
        Assert.Equal(180.0, pivot.ValueAt(CellRef.Parse("D4")));   // total Ene
        Assert.Equal(250.0, pivot.ValueAt(CellRef.Parse("D6")));   // total general
        wb.Engine.SetInput(s, CellRef.Parse("C3"), "60");
        SheetOps.BuildPivot(wb, wb.Pivots[0]);
        Assert.Equal(260.0, pivot.ValueAt(CellRef.Parse("D6")));
    }

    [Fact]
    public void Formato_condicional_y_validacion()
    {
        var wb = BuildRich();
        var s = wb.Sheets[0];
        Assert.NotNull(SheetOps.ConditionalStyle(s, CellRef.Parse("D2")));     // 25,000 > 10,000
        Assert.Null(SheetOps.ConditionalStyle(s, CellRef.Parse("D4")));        // 1,500
        var dv = SheetOps.ValidationAt(s, CellRef.Parse("I3"))!;
        Assert.Equal(new[] { "Pendiente", "Pagado", "Anulado" }, SheetOps.ListOptions(wb, s, dv));
        Assert.True(SheetOps.IsValid(wb, s, dv, "pagado"));
        Assert.False(SheetOps.IsValid(wb, s, dv, "Quizás"));
        var whole = SheetOps.ValidationAt(s, CellRef.Parse("B2"))!;
        Assert.False(SheetOps.IsValid(wb, s, whole, 2.5));
        Assert.True(SheetOps.IsValid(wb, s, whole, 7.0));
    }

    [Fact]
    public void Csv_con_acentos_y_RD()
    {
        var csv = "Cliente;Monto;Fecha\r\n\"Pérez, Ana\";RD$1,500.00;21/11/2026\r\nJosé;2500;01/12/2026\r\n";
        var bytes = System.Text.Encoding.GetEncoding(28591) is var _ ? System.Text.Encoding.UTF8.GetBytes(csv) : Array.Empty<byte>();
        var wb = Csv.Import(bytes);
        var s = wb.Sheets[0];
        Assert.Equal("Pérez, Ana", s.ValueAt(CellRef.Parse("A2")));
        Assert.Equal(1500.0, s.ValueAt(CellRef.Parse("B2")));
        Assert.Equal(46347.0, s.ValueAt(CellRef.Parse("C2")));
        var exported = System.Text.Encoding.UTF8.GetString(Csv.Export(s));
        Assert.Contains("\"Pérez, Ana\",RD$1,500.00", exported.Replace("\"RD$1,500.00\"", "RD$1,500.00"));
        Assert.Contains("José,2500,01/12/2026", exported);
    }

    [Fact]
    public void Archivo_danado_da_error_claro() =>
        Assert.Throws<InvalidDataException>(() => XlsxReader.Read(new byte[] { 1, 2, 3 }));
}

internal static class TestExtensions
{
    public static T Also<T>(this T value, Action<T> action)
    {
        action(value);
        return value;
    }
}
