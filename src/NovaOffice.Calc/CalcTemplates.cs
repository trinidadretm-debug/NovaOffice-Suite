using System.Globalization;
using NovaOffice.Calc.Engine;

namespace NovaOffice.Calc;

/// <summary>Plantillas integradas de NovaCalc.</summary>
public static class CalcTemplates
{
    private static readonly CellStyle Title = CellStyle.Default with { Bold = true, FontSize = 18, FontColor = "#217346" };
    private static readonly CellStyle Header = CellStyle.Default with { Bold = true, Fill = "#217346", FontColor = "#FFFFFF", HAlign = HAlign.Center, Borders = Borders.All, BorderColor = "#BFBFBF" };
    private static readonly CellStyle Money = CellStyle.Default with { NumberFormat = "\"RD$\"#,##0.00", Borders = Borders.All, BorderColor = "#BFBFBF" };
    private static readonly CellStyle Boxed = CellStyle.Default with { Borders = Borders.All, BorderColor = "#BFBFBF" };
    private static readonly CellStyle TotalLabel = CellStyle.Default with { Bold = true, HAlign = HAlign.Right };
    private static readonly CellStyle TotalMoney = CellStyle.Default with { Bold = true, NumberFormat = "\"RD$\"#,##0.00", Fill = "#E2EFDA", Borders = Borders.All, BorderColor = "#BFBFBF" };

    public static Workbook Create(string templateId) => templateId switch
    {
        "calc.factura" => Invoice(),
        "calc.presupuesto" => Quote(),
        "calc.calendario" => Calendar(DateTime.Today.Year),
        "calc.presupuesto-familiar" => FamilyBudget(),
        _ => Workbook.CreateBlank(),
    };

    private sealed class Builder
    {
        public Builder(string sheet)
        {
            Workbook = new Workbook();
            Sheet = new Worksheet(sheet);
            Workbook.Sheets.Add(Sheet);
        }

        public Workbook Workbook { get; }
        public Worksheet Sheet { get; }

        public Builder Put(string cell, string input, CellStyle? style = null)
        {
            var at = CellRef.Parse(cell);
            Workbook.Engine.SetInput(Sheet, at, input);
            if (style is not null)
            {
                var c = Sheet.GetOrCreate(at);
                var format = c.Style.NumberFormat;
                c.Style = style.NumberFormat == "General" && format != "General" ? style with { NumberFormat = format } : style;
                Sheet.Set(at, c);
            }
            return this;
        }

        public Builder Widths(params double[] widths)
        {
            for (var i = 0; i < widths.Length; i++) Sheet.ColumnWidths[i] = widths[i];
            return this;
        }

        public Workbook Done()
        {
            Workbook.Engine.RecalculateAll();
            return Workbook;
        }
    }

    private static Workbook Invoice()
    {
        var b = new Builder("Factura").Widths(90, 260, 80, 110, 120);
        b.Put("A1", "FACTURA", Title).Put("D1", "No.", TotalLabel).Put("E1", "F-0001", Boxed);
        b.Put("D2", "Fecha:", TotalLabel).Put("E2", DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), Boxed);
        b.Put("A3", "[Su empresa] · RNC [número] · [teléfono]");
        b.Put("A5", "Cliente:", CellStyle.Default with { Bold = true }).Put("B5", "[Nombre del cliente]");
        b.Put("A6", "RNC/Cédula:", CellStyle.Default with { Bold = true }).Put("B6", "[número]");
        foreach (var (col, text) in new[] { ("A8", "Código"), ("B8", "Descripción"), ("C8", "Cant."), ("D8", "Precio"), ("E8", "Importe") }) b.Put(col, text, Header);
        var items = new[] { ("P-001", "Instalación de inversor", "1", "12500"), ("P-002", "Batería de ciclo profundo", "2", "8900"), ("S-010", "Mano de obra (horas)", "3", "850") };
        for (var i = 0; i < 10; i++)
        {
            var row = 9 + i;
            if (i < items.Length)
            {
                b.Put($"A{row}", items[i].Item1, Boxed).Put($"B{row}", items[i].Item2, Boxed).Put($"C{row}", items[i].Item3, Boxed).Put($"D{row}", items[i].Item4, Money);
            }
            else
            {
                b.Put($"A{row}", "", Boxed).Put($"B{row}", "", Boxed).Put($"C{row}", "", Boxed).Put($"D{row}", "", Money);
            }
            b.Put($"E{row}", $"=SI(C{row}=\"\",\"\",C{row}*D{row})", Money);
        }
        b.Put("D20", "Subtotal", TotalLabel).Put("E20", "=SUMA(E9:E18)", Money);
        b.Put("C21", "18%", CellStyle.Default with { NumberFormat = "0%", HAlign = HAlign.Right });
        b.Put("D21", "ITBIS", TotalLabel).Put("E21", "=E20*C21", Money);
        b.Put("D22", "TOTAL", TotalLabel).Put("E22", "=E20+E21", TotalMoney);
        b.Put("A24", "Gracias por su preferencia. Condiciones: pago a 30 días.", CellStyle.Default with { Italic = true, FontColor = "#595959" });
        b.Sheet.FreezeRows = 8;
        return b.Done();
    }

    private static Workbook Quote()
    {
        var b = new Builder("Presupuesto").Widths(260, 80, 90, 110, 120);
        b.Put("A1", "Presupuesto de materiales y mano de obra", Title);
        b.Put("A2", "Cliente: [nombre] · Válido por 15 días");
        foreach (var (col, text) in new[] { ("A4", "Concepto"), ("B4", "Cant."), ("C4", "Unidad"), ("D4", "Precio unit."), ("E4", "Total") }) b.Put(col, text, Header);
        var rows = new[]
        {
            ("Cable THHN #12 (rollo)", "2", "rollo", "3200"), ("Breaker 20 A", "4", "ud.", "450"), ("Tubería EMT 1/2\"", "12", "ud.", "180"),
            ("Mano de obra electricista", "16", "hora", "600"), ("Transporte", "1", "viaje", "1500"),
        };
        for (var i = 0; i < rows.Length; i++)
        {
            var r = 5 + i;
            b.Put($"A{r}", rows[i].Item1, Boxed).Put($"B{r}", rows[i].Item2, Boxed).Put($"C{r}", rows[i].Item3, Boxed)
             .Put($"D{r}", rows[i].Item4, Money).Put($"E{r}", $"=B{r}*D{r}", Money);
        }
        b.Put("D11", "Subtotal", TotalLabel).Put("E11", "=SUMA(E5:E9)", Money);
        b.Put("D12", "Imprevistos (10 %)", TotalLabel).Put("E12", "=E11*10%", Money);
        b.Put("D13", "ITBIS (18 %)", TotalLabel).Put("E13", "=(E11+E12)*18%", Money);
        b.Put("D14", "TOTAL", TotalLabel).Put("E14", "=E11+E12+E13", TotalMoney);
        b.Sheet.ConditionalFormats.Add(new ConditionalFormat(RangeRef.Parse("E5:E9"), ConditionKind.ColorScale, LowColor: "#FFFFFF", HighColor: "#F4B183"));
        return b.Done();
    }

    private static Workbook Calendar(int year)
    {
        var b = new Builder($"Calendario {year}");
        var months = CultureInfo.GetCultureInfo("es-DO").DateTimeFormat.MonthNames;
        var days = new[] { "Do", "Lu", "Ma", "Mi", "Ju", "Vi", "Sá" };
        b.Put("A1", $"Calendario {year}", Title);
        for (var c = 0; c < 23; c++) b.Sheet.ColumnWidths[c] = c % 8 == 7 ? 16 : 32;
        for (var m = 0; m < 12; m++)
        {
            var blockRow = 2 + m / 3 * 9;
            var blockCol = m % 3 * 8;
            var monthCell = new CellRef(blockRow, blockCol);
            var name = months[m];
            b.Put(monthCell.ToString(), char.ToUpper(name[0]) + name[1..], CellStyle.Default with { Bold = true, FontColor = "#217346", FontSize = 12 });
            b.Sheet.Merges.Add(new RangeRef(blockRow, blockCol, blockRow, blockCol + 6));
            for (var d = 0; d < 7; d++) b.Put(new CellRef(blockRow + 1, blockCol + d).ToString(), days[d], Header);
            var first = new DateTime(year, m + 1, 1);
            var offset = (int)first.DayOfWeek;
            for (var day = 1; day <= DateTime.DaysInMonth(year, m + 1); day++)
            {
                var index = offset + day - 1;
                var at = new CellRef(blockRow + 2 + index / 7, blockCol + index % 7);
                var weekend = index % 7 is 0 or 6;
                b.Put(at.ToString(), day.ToString(CultureInfo.InvariantCulture), CellStyle.Default with { HAlign = HAlign.Center, FontColor = weekend ? "#C00000" : "#000000" });
            }
        }
        return b.Done();
    }

    private static Workbook FamilyBudget()
    {
        var b = new Builder("Presupuesto familiar").Widths(220, 120, 120, 120);
        b.Put("A1", "Presupuesto familiar del mes", Title);
        foreach (var (col, text) in new[] { ("A3", "Ingresos"), ("B3", "Previsto"), ("C3", "Real"), ("D3", "Diferencia") }) b.Put(col, text, Header);
        var income = new[] { ("Salario 1", "45000", "45000"), ("Salario 2", "32000", "32000"), ("Ingresos extra", "5000", "3500") };
        for (var i = 0; i < income.Length; i++)
        {
            var r = 4 + i;
            b.Put($"A{r}", income[i].Item1, Boxed).Put($"B{r}", income[i].Item2, Money).Put($"C{r}", income[i].Item3, Money).Put($"D{r}", $"=C{r}-B{r}", Money);
        }
        b.Put("A7", "Total ingresos", TotalLabel).Put("B7", "=SUMA(B4:B6)", TotalMoney).Put("C7", "=SUMA(C4:C6)", TotalMoney).Put("D7", "=C7-B7", TotalMoney);

        foreach (var (col, text) in new[] { ("A9", "Gastos"), ("B9", "Previsto"), ("C9", "Real"), ("D9", "Diferencia") }) b.Put(col, text, Header);
        var expenses = new[]
        {
            ("Alquiler o hipoteca", "18000", "18000"), ("Electricidad (EDE)", "3500", "4200"), ("Agua", "600", "600"), ("Internet y teléfono", "2500", "2500"),
            ("Supermercado", "15000", "16800"), ("Transporte y combustible", "6000", "5400"), ("Inversor y baterías (ahorro)", "2000", "2000"),
            ("Educación", "8000", "8000"), ("Salud", "3000", "1800"), ("Ocio", "4000", "4600"),
        };
        for (var i = 0; i < expenses.Length; i++)
        {
            var r = 10 + i;
            b.Put($"A{r}", expenses[i].Item1, Boxed).Put($"B{r}", expenses[i].Item2, Money).Put($"C{r}", expenses[i].Item3, Money).Put($"D{r}", $"=B{r}-C{r}", Money);
        }
        b.Put("A20", "Total gastos", TotalLabel).Put("B20", "=SUMA(B10:B19)", TotalMoney).Put("C20", "=SUMA(C10:C19)", TotalMoney).Put("D20", "=B20-C20", TotalMoney);
        b.Put("A22", "Ahorro del mes", CellStyle.Default with { Bold = true, FontSize = 13 }).Put("C22", "=C7-C20", TotalMoney);
        b.Put("A23", "% de ahorro", TotalLabel).Put("C23", "=SI.ERROR(C22/C7,0)", CellStyle.Default with { NumberFormat = "0.0%", Bold = true });
        b.Sheet.ConditionalFormats.Add(new ConditionalFormat(RangeRef.Parse("D10:D19"), ConditionKind.LessThan, 0));
        b.Sheet.Charts.Add(new ChartModel { Kind = ChartKind.Pie, Data = RangeRef.Parse("A9:A19").Union(RangeRef.Parse("C9:C19")), Title = "Gastos previstos", Left = 610, Top = 40, Width = 420, Height = 300 });
        return b.Done();
    }
}
