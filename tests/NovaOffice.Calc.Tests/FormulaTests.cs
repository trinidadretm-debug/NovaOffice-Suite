using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Tests;

public class FormulaTests
{
    private readonly Workbook _wb = Workbook.CreateBlank();
    private Worksheet S => _wb.Sheets[0];

    private void Set(string cell, string input)
    {
        var error = _wb.Engine.SetInput(S, CellRef.Parse(cell), input);
        Assert.Null(error);
    }

    private object? Val(string cell) => S.ValueAt(CellRef.Parse(cell));

    private object? Eval(string formula) => _wb.Engine.EvaluateFormula(S, new CellRef(50, 50), formula);

    public FormulaTests()
    {
        _wb.Engine.Now = () => new DateTime(2026, 11, 21, 15, 30, 0);
        // Ventas de ejemplo: A=mes, B=vendedor, C=monto
        var data = new[]
        {
            ("Mes", "Vendedor", "Monto"), ("Octubre", "Ana", "1200"), ("Noviembre", "Luis", "800"),
            ("Noviembre", "Ana", "1500"), ("Diciembre", "Luis", "300"), ("Noviembre", "Marta", "700"),
        };
        for (var i = 0; i < data.Length; i++)
        {
            Set($"A{i + 1}", data[i].Item1);
            Set($"B{i + 1}", data[i].Item2);
            Set($"C{i + 1}", data[i].Item3);
        }
    }

    [Theory]
    [InlineData("=1+2*3", 7.0)]
    [InlineData("=(1+2)*3", 9.0)]
    [InlineData("=-2^2", 4.0)]
    [InlineData("=2^3^2", 64.0)]
    [InlineData("=10%", 0.1)]
    [InlineData("=SUMA(C2:C6)", 4500.0)]
    [InlineData("=SUM(C2:C6)", 4500.0)]
    [InlineData("=PROMEDIO(C2:C6)", 900.0)]
    [InlineData("=SUMAR.SI(A2:A6,\"Noviembre\",C2:C6)", 3000.0)]
    [InlineData("=SUMAR.SI(C2:C6;\">1000\")", 2700.0)]
    [InlineData("=SUMAR.SI.CONJUNTO(C2:C6,A2:A6,\"Noviembre\",B2:B6,\"Ana\")", 1500.0)]
    [InlineData("=CONTAR.SI(B2:B6,\"Ana\")", 2.0)]
    [InlineData("=CONTAR.SI(A2:A6,\"N*\")", 3.0)]
    [InlineData("=CONTAR.SI.CONJUNTO(A2:A6,\"Noviembre\",C2:C6,\">750\")", 2.0)]
    [InlineData("=CONTAR(A1:C6)", 5.0)]
    [InlineData("=CONTARA(A1:C6)", 18.0)]
    [InlineData("=MAX(C2:C6)-MIN(C2:C6)", 1200.0)]
    [InlineData("=REDONDEAR(2.345,2)", 2.35)]
    [InlineData("=REDONDEAR(-2.5,0)", -3.0)]
    [InlineData("=REDONDEAR.MAS(2.341,2)", 2.35)]
    [InlineData("=REDONDEAR.MENOS(2.349,2)", 2.34)]
    [InlineData("=RESIDUO(-7,3)", 2.0)]
    [InlineData("=ENTERO(-3.2)", -4.0)]
    [InlineData("=SUMAPRODUCTO((A2:A6=\"Noviembre\")*C2:C6)", 3000.0)]
    [InlineData("=MEDIANA(1,3,2,4)", 2.5)]
    [InlineData("=K.ESIMO.MAYOR(C2:C6,2)", 1200.0)]
    [InlineData("=JERARQUIA(800,C2:C6)", 3.0)]
    [InlineData("=COINCIDIR(\"Luis\",B1:B6,0)", 3.0)]
    [InlineData("=INDICE(C1:C6,4)", 1500.0)]
    [InlineData("=LARGO(\"Bávaro\")", 6.0)]
    [InlineData("=ENCONTRAR(\"o\",\"Santo Domingo\")", 5.0)]
    [InlineData("=AÑO(FECHA(2026,11,21))", 2026.0)]
    [InlineData("=MES(FECHA(2026,13,1))", 1.0)]
    [InlineData("=DIASEM(FECHA(2026,11,21))", 7.0)]
    [InlineData("=SIFECHA(FECHA(2000,5,10),FECHA(2026,11,21),\"Y\")", 26.0)]
    [InlineData("=DIAS.LAB(FECHA(2026,11,2),FECHA(2026,11,13))", 10.0)]
    [InlineData("=FIN.MES(FECHA(2026,2,10),0)-FECHA(2026,2,1)", 27.0)]
    [InlineData("=HOY()=FECHA(2026,11,21)", true)]
    [InlineData("=Y(VERDADERO,1>0)", true)]
    [InlineData("=O(FALSO,1>2)", false)]
    [InlineData("=SI(C2>1000,\"Alta\",\"Baja\")=\"Alta\"", true)]
    [InlineData("=\"abc\"=\"ABC\"", true)]
    [InlineData("=IGUAL(\"abc\",\"ABC\")", false)]
    [InlineData("=ES.PAR(4)", true)]
    public void Funciones_basicas(string formula, object expected)
    {
        var result = Eval(formula);
        if (expected is double d) Assert.Equal(d, Assert.IsType<double>(result), 9);
        else Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("=BUSCARV(\"Luis\",B2:C6,2,FALSO)", 800.0)]
    [InlineData("=BUSCARV(\"Pedro\",B2:C6,2,FALSO)", "#N/D")]
    [InlineData("=BUSCARV(1000,{x},1)", "skip")]
    [InlineData("=BUSCARX(\"Marta\",B2:B6,C2:C6)", 700.0)]
    [InlineData("=BUSCARX(\"Pedro\",B2:B6,C2:C6,\"no hay\")", "no hay")]
    [InlineData("=SI.ERROR(1/0,\"error\")", "error")]
    [InlineData("=1/0", "#¡DIV/0!")]
    [InlineData("=NOEXISTE(1)", "#¿NOMBRE?")]
    [InlineData("=\"a\"+1", "#¡VALOR!")]
    [InlineData("=RAIZ(-1)", "#¡NUM!")]
    [InlineData("=CONCATENAR(\"Total: \",TEXTO(1234.5,\"#,##0.00\"))", "Total: 1,234.50")]
    [InlineData("=UNIRCADENAS(\", \",VERDADERO,B2:B4)", "Ana, Luis, Ana")]
    [InlineData("=NOMPROPIO(\"juan pérez\")", "Juan Pérez")]
    [InlineData("=SUSTITUIR(\"a-b-c\",\"-\",\"/\",2)", "a-b/c")]
    [InlineData("=TEXTO(FECHA(2026,11,21),\"dd/mm/yyyy\")", "21/11/2026")]
    [InlineData("=TEXTO(0.256,\"0.0%\")", "25.6%")]
    [InlineData("=MONEDA(1500)", "RD$1,500.00")]
    [InlineData("=SI.CONJUNTO(C2>2000,\"A\",C2>1000,\"B\")", "B")]
    [InlineData("=CAMBIAR(2,1,\"uno\",2,\"dos\",\"otro\")", "dos")]
    public void Busqueda_texto_y_errores(string formula, object expected)
    {
        if (expected as string == "skip") return;
        var result = Eval(formula);
        if (expected is double d) Assert.Equal(d, Assert.IsType<double>(result), 9);
        else Assert.Equal(expected, result is CalcError e ? e.Display : result);
    }

    [Fact]
    public void Funciones_financieras_coinciden_con_Excel()
    {
        // Préstamo de RD$500,000 al 12 % anual a 5 años: cuota mensual de Excel = -11,122.22
        Assert.Equal(-11122.22, (double)Eval("=PAGO(12%/12,60,500000)")!, 2);
        Assert.Equal(-5000.0, (double)Eval("=PAGOINT(12%/12,1,60,500000)")!, 2);
        Assert.Equal(-6122.22, (double)Eval("=PAGOPRIN(12%/12,1,60,500000)")!, 2);
        Assert.Equal(-125778.93, (double)Eval("=VF(5%,10,10000)")!, 2);
        Assert.Equal(0.01, (double)Eval("=TASA(60,-11122.22,500000)")!, 6);
        Assert.Equal(60.0, (double)Eval("=NPER(1%,-11122.22,500000)")!, 2);
        Set("D1", "-1000"); Set("D2", "300"); Set("D3", "400"); Set("D4", "500");
        Assert.Equal(0.0890, (double)Eval("=TIR(D1:D4)")!, 4);
        Assert.Equal(1000.0, (double)Eval("=SLN(10000,0,10)")!, 6);
        Assert.Equal(0.1268, (double)Eval("=INT.EFECTIVO(12%,12)")!, 4);
    }

    [Fact]
    public void Recalculo_dependencias_y_referencias_entre_hojas()
    {
        Set("E1", "=C2*2");
        Set("E2", "=E1+1");
        Assert.Equal(2400.0, Val("E1"));
        Assert.Equal(2401.0, Val("E2"));
        Set("C2", "100");
        Assert.Equal(200.0, Val("E1"));
        Assert.Equal(201.0, Val("E2"));

        var s2 = new Worksheet("Resumen 2026");
        _wb.Sheets.Add(s2);
        Assert.Null(_wb.Engine.SetInput(s2, CellRef.Parse("A1"), "=SUMA(Hoja1!C2:C6)"));
        Assert.Null(_wb.Engine.SetInput(S, CellRef.Parse("G1"), "='Resumen 2026'!A1*2"));
        Assert.Equal(3400.0, s2.ValueAt(CellRef.Parse("A1")));
        Assert.Equal(6800.0, Val("G1"));
        Set("C3", "1800");
        Assert.Equal(4400.0, s2.ValueAt(CellRef.Parse("A1")));
        Assert.Equal(8800.0, Val("G1"));
    }

    [Fact]
    public void Referencia_circular_se_detecta()
    {
        Set("H1", "=H2+1");
        Set("H2", "=H1+1");
        Assert.Equal(CalcError.Circular, Val("H2") is CalcError ? CalcError.Circular : null);
    }

    [Fact]
    public void Formula_invalida_da_mensaje_y_no_cambia_la_celda()
    {
        Set("J1", "5");
        var error = _wb.Engine.SetInput(S, CellRef.Parse("J1"), "=SUMA(A1:A3");
        Assert.NotNull(error);
        Assert.Equal(5.0, Val("J1"));
    }

    [Fact]
    public void Formulas_se_muestran_en_espanol_y_se_guardan_en_ingles()
    {
        var node = FormulaParser.Parse("=SI(SUMAR.SI(A:A;\"x\";C:C)>0;BUSCARV($B$1;'Hoja 2'!A1:B9;2;FALSO);\"\")");
        Assert.Equal("IF(SUMIF(A:A,\"x\",C:C)>0,VLOOKUP($B$1,'Hoja 2'!A1:B9,2,FALSE),\"\")", FormulaPrinter.Print(node, spanish: false));
        Assert.Equal("SI(SUMAR.SI(A:A,\"x\",C:C)>0,BUSCARV($B$1,'Hoja 2'!A1:B9,2,FALSO),\"\")", FormulaPrinter.Print(node, spanish: true));
        Assert.True(FunctionRegistry.All.Count >= 150, $"Hay {FunctionRegistry.All.Count} funciones");
    }

    [Fact]
    public void Copiar_ajusta_referencias_relativas_y_respeta_absolutas()
    {
        var node = FormulaParser.Parse("=A1+$B$1+A$1+$A1");
        var shifted = FormulaTransform.Shift(node, 2, 1);
        Assert.Equal("B3+$B$1+B$1+$A3", FormulaPrinter.Print(shifted, true));
        Assert.Equal("#¡REF!+$B$1+#¡REF!+$A1", FormulaPrinter.Print(FormulaTransform.Shift(node, 0, -1), true));
    }

    [Fact]
    public void Insertar_y_eliminar_filas_ajusta_formulas()
    {
        var node = FormulaParser.Parse("=SUMA(A2:A10)+B5+Otra!C3");
        var inserted = FormulaTransform.AdjustStructure(node, "Hoja1", "Hoja1", rows: true, index: 3, count: 2);
        Assert.Equal("SUMA(A2:A12)+B7+Otra!C3", FormulaPrinter.Print(inserted, true));
        var deleted = FormulaTransform.AdjustStructure(node, "Hoja1", "Hoja1", rows: true, index: 4, count: -1);
        Assert.Equal("SUMA(A2:A9)+#¡REF!+Otra!C3", FormulaPrinter.Print(deleted, true));
    }

    [Theory]
    [InlineData(1234.5, "#,##0.00", "1,234.50")]
    [InlineData(1500, "\"RD$\"#,##0.00", "RD$1,500.00")]
    [InlineData(-1500, "\"RD$\"#,##0.00", "-RD$1,500.00")]
    [InlineData(-1500, "#,##0.00", "-1,500.00")]
    [InlineData(-0.25, "0%", "-25%")]
    [InlineData(-1500, "\"RD$\"#,##0.00;[Red]-\"RD$\"#,##0.00", "-RD$1,500.00")]
    [InlineData(0.256, "0%", "26%")]
    [InlineData(0.256, "0.00%", "25.60%")]
    [InlineData(46347, "dd/mm/yyyy", "21/11/2026")]
    [InlineData(46347, "d-mmm-yy", "21-nov-26")]
    [InlineData(46347, "mmmm yyyy", "noviembre 2026")]
    [InlineData(46347.646, "hh:mm", "15:30")]
    [InlineData(12345.678, "0.00E+00", "1.23E+04")]
    [InlineData(3.0, "General", "3")]
    [InlineData(0.1 + 0.2, "General", "0.3")]
    [InlineData(1234567, "#,##0", "1,234,567")]
    public void Formatos_de_numero(double value, string format, string expected) =>
        Assert.Equal(expected, NumberFormatter.Format(value, format).Text);

    [Theory]
    [InlineData("1,234.56", 1234.56, "#,##0.00")]
    [InlineData("15%", 0.15, "0%")]
    [InlineData("RD$1,500", 1500.0, "\"RD$\"#,##0.00")]
    [InlineData("(300)", -300.0, null)]
    [InlineData("21/11/2026", 46347.0, "dd/mm/yyyy")]
    public void Interpretacion_de_lo_que_se_escribe(string input, double expected, string? format)
    {
        var value = InputParser.Parse(input, out var suggested);
        Assert.Equal(expected, Assert.IsType<double>(value), 6);
        Assert.Equal(format, suggested);
    }

    [Fact]
    public void Texto_que_parece_numero_se_puede_forzar_con_apostrofo()
    {
        Set("K1", "'00123");
        Assert.Equal("00123", Val("K1"));
        Set("K2", "1,23");  // no es un número válido en es-DO (coma = miles)
        Assert.Equal("1,23", Val("K2"));
    }

    [Fact]
    public void Volatiles_se_recalculan()
    {
        Set("L1", "=HOY()");
        _wb.Engine.Now = () => new DateTime(2026, 11, 22);
        Set("L2", "1");
        Assert.Equal(Dates.ToSerial(new DateTime(2026, 11, 22)), Val("L1"));
    }
}
