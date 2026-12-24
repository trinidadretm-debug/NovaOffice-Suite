using System.Globalization;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NovaOffice.Calc.Engine.Formulas;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace NovaOffice.Calc.Engine.IO;

/// <summary>Abre un .xlsx (de Excel, LibreOffice o NovaCalc) y lo convierte en <see cref="Workbook"/>.</summary>
public static class XlsxReader
{
    private static readonly Dictionary<uint, string> BuiltInFormats = new()
    {
        [0] = "General", [1] = "0", [2] = "0.00", [3] = "#,##0", [4] = "#,##0.00",
        [5] = "\"RD$\"#,##0;-\"RD$\"#,##0", [6] = "\"RD$\"#,##0;[Red]-\"RD$\"#,##0", [7] = "\"RD$\"#,##0.00;-\"RD$\"#,##0.00", [8] = "\"RD$\"#,##0.00;[Red]-\"RD$\"#,##0.00",
        [9] = "0%", [10] = "0.00%", [11] = "0.00E+00", [12] = "General", [13] = "General",
        [14] = "dd/mm/yyyy", [15] = "d-mmm-yy", [16] = "d-mmm", [17] = "mmm-yy", [18] = "h:mm AM/PM", [19] = "h:mm:ss AM/PM",
        [20] = "hh:mm", [21] = "hh:mm:ss", [22] = "dd/mm/yyyy hh:mm", [37] = "#,##0;-#,##0", [38] = "#,##0;[Red]-#,##0",
        [39] = "#,##0.00;-#,##0.00", [40] = "#,##0.00;[Red]-#,##0.00", [45] = "mm:ss", [46] = "[h]:mm:ss", [47] = "mm:ss.0", [48] = "0.0E+0", [49] = "@",
    };

    public static Workbook Read(byte[] bytes)
    {
        using var ms = new MemoryStream(bytes, writable: false);
        try
        {
            using var doc = SpreadsheetDocument.Open(ms, false);
            return ReadCore(doc);
        }
        catch (OpenXmlPackageException ex)
        {
            throw new InvalidDataException("El archivo no es un libro de Excel válido o está dañado.", ex);
        }
        catch (Exception ex) when (ex is not (InvalidDataException or OutOfMemoryException))
        {
            // XML mal formado, valores imposibles, partes que faltan…
            throw new InvalidDataException("El archivo no es un libro de Excel válido o está dañado.", ex);
        }
    }

    private static Workbook ReadCore(SpreadsheetDocument doc)
    {
        var wbPart = doc.WorkbookPart ?? throw new InvalidDataException("El libro no tiene contenido.");
        var wb = new Workbook { Title = doc.PackageProperties.Title ?? "", Author = doc.PackageProperties.Creator ?? "" };
        var strings = wbPart.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>()
            .Select(i => i.Text?.Text ?? string.Concat(i.Descendants<Text>().Select(t => t.Text))).ToList() ?? new List<string>();
        var styles = ReadStyles(wbPart.WorkbookStylesPart?.Stylesheet);

        var sheetElements = wbPart.Workbook?.Sheets?.Elements<Sheet>().ToList() ?? new List<Sheet>();
        // Primero se crean todas las hojas (las fórmulas pueden apuntar a hojas posteriores).
        foreach (var s in sheetElements) wb.Sheets.Add(new Worksheet(s.Name?.Value ?? wb.NextSheetName()));

        for (var i = 0; i < sheetElements.Count; i++)
        {
            if (sheetElements[i].Id?.Value is not { } rid || wbPart.GetPartById(rid) is not WorksheetPart wsPart) continue;
            ReadSheet(wb, wb.Sheets[i], wsPart, strings, styles);
        }
        if (wb.Sheets.Count == 0) wb.Sheets.Add(new Worksheet("Hoja1"));

        foreach (var custom in wbPart.CustomXmlParts)
        {
            using var stream = custom.GetStream();
            var xml = new StreamReader(stream).ReadToEnd();
            if (!xml.Contains(XlsxWriter.PivotNamespace)) continue;
            var start = xml.IndexOf("<![CDATA[", StringComparison.Ordinal);
            var end = xml.IndexOf("]]>", StringComparison.Ordinal);
            if (start < 0 || end < 0) continue;
            var dtos = JsonSerializer.Deserialize<List<PivotDto>>(xml[(start + 9)..end]) ?? new();
            wb.Pivots.AddRange(dtos.Select(d => d.ToDefinition()));
        }

        wb.Engine.RecalculateAll();
        return wb;
    }

    private static void ReadSheet(Workbook wb, Worksheet sheet, WorksheetPart part, List<string> strings, List<CellStyle> styles)
    {
        var ws = part.Worksheet ?? throw new InvalidDataException($"La hoja «{sheet.Name}» está dañada.");
        var view = ws.GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>();
        if (view?.ShowGridLines?.Value == false) sheet.ShowGridLines = false;
        if (view?.GetFirstChild<Pane>() is { } pane && pane.State?.Value == PaneStateValues.Frozen)
        {
            sheet.FreezeCols = (int)Math.Clamp(pane.HorizontalSplit?.Value ?? 0, 0, 200);
            sheet.FreezeRows = (int)Math.Clamp(pane.VerticalSplit?.Value ?? 0, 0, 1000);
        }

        foreach (var col in ws.GetFirstChild<Columns>()?.Elements<Column>() ?? Enumerable.Empty<Column>())
        {
            if (col.Width?.Value is not { } width || col.Min?.Value is not { } min || col.Max?.Value is not { } max) continue;
            if (min is 0 or > CellRef.MaxCols) continue;
            for (var c = min; c <= Math.Min(max, min + 200); c++)
                sheet.ColumnWidths[(int)c - 1] = col.Hidden?.Value == true ? 0 : XlsxWriter.CharsToPixels(width);
        }

        var sharedFormulas = new Dictionary<uint, (Node Node, CellRef Origin)>();
        var nextRow = 0;
        foreach (var row in ws.GetFirstChild<SheetData>()?.Elements<Row>() ?? Enumerable.Empty<Row>())
        {
            // El número de fila es opcional: sin él, es la siguiente a la anterior.
            var rowIndex = row.RowIndex?.Value is { } number ? (int)Math.Min(number, int.MaxValue) - 1 : nextRow;
            if (rowIndex is < 0 or >= CellRef.MaxRows) continue;
            nextRow = rowIndex + 1;
            if (row.CustomHeight?.Value == true && row.Height?.Value is { } h) sheet.RowHeights[rowIndex] = Math.Round(h * 96 / 72);
            if (row.Hidden?.Value == true) sheet.HiddenRows.Add(rowIndex);

            var colIndex = 0;
            foreach (var c in row.Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>())
            {
                var at = c.CellReference?.Value is { } r && CellRef.TryParse(r, out var parsed) ? parsed : new CellRef(rowIndex, colIndex);
                colIndex = at.Col + 1;
                var cell = new Cell();
                if (c.StyleIndex?.Value is { } si && si < styles.Count) cell.Style = styles[(int)si];
                cell.Value = ReadValue(c, strings);
                cell.Formula = ReadFormula(c.CellFormula, at, sharedFormulas);
                if (!cell.IsEmpty && at.IsValid) sheet.Set(at, cell);
            }
        }

        foreach (var m in ws.GetFirstChild<MergeCells>()?.Elements<MergeCell>() ?? Enumerable.Empty<MergeCell>())
            if (m.Reference?.Value is { } r && RangeRef.TryParse(r, out var range)) sheet.Merges.Add(range);

        if (ws.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.AutoFilter>()?.Reference?.Value is { } af && RangeRef.TryParse(af, out var afRange))
            sheet.Filter = new Engine.AutoFilter(afRange);

        foreach (var cf in ws.Elements<ConditionalFormatting>())
        {
            var refs = cf.SequenceOfReferences?.InnerText?.Split(' ').FirstOrDefault();
            if (refs is null || !RangeRef.TryParse(refs, out var range)) continue;
            foreach (var rule in cf.Elements<ConditionalFormattingRule>())
                if (ReadConditional(rule, range, part) is { } format) sheet.ConditionalFormats.Add(format);
        }

        foreach (var dv in ws.GetFirstChild<DataValidations>()?.Elements<DocumentFormat.OpenXml.Spreadsheet.DataValidation>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Spreadsheet.DataValidation>())
            if (ReadValidation(dv) is { } v) sheet.Validations.Add(v);

        if (part.DrawingsPart?.WorksheetDrawing is { } drawing)
        {
            foreach (var anchor in drawing.Elements<XDR.TwoCellAnchor>())
            {
                var chartRef = anchor.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().FirstOrDefault();
                if (chartRef?.Id?.Value is not { } id || part.DrawingsPart.GetPartById(id) is not ChartPart chartPart) continue;
                var chart = ChartXml.Read(chartPart, wb);
                if (chart is null) continue;
                var (left, top) = MarkerToPixels(sheet, anchor.FromMarker);
                var (right, bottom) = MarkerToPixels(sheet, anchor.ToMarker);
                chart.Left = left;
                chart.Top = top;
                chart.Width = Math.Max(120, right - left);
                chart.Height = Math.Max(90, bottom - top);
                sheet.Charts.Add(chart);
            }
        }
    }

    private static (double X, double Y) MarkerToPixels(Worksheet sheet, OpenXmlCompositeElement? marker)
    {
        if (marker is null) return (0, 0);
        var col = int.TryParse(marker.GetFirstChild<XDR.ColumnId>()?.Text, out var c) ? Math.Clamp(c, 0, CellRef.MaxCols) : 0;
        var row = int.TryParse(marker.GetFirstChild<XDR.RowId>()?.Text, out var r) ? Math.Clamp(r, 0, CellRef.MaxRows) : 0;
        var colOff = long.TryParse(marker.GetFirstChild<XDR.ColumnOffset>()?.Text, out var co) ? co / 9525.0 : 0;
        var rowOff = long.TryParse(marker.GetFirstChild<XDR.RowOffset>()?.Text, out var ro) ? ro / 9525.0 : 0;
        double x = colOff, y = rowOff;
        for (var i = 0; i < col; i++) x += sheet.ColumnWidth(i);
        for (var i = 0; i < row; i++) y += sheet.RowHeight(i);
        return (x, y);
    }

    private static object? ReadValue(DocumentFormat.OpenXml.Spreadsheet.Cell c, List<string> strings)
    {
        var text = c.CellValue?.Text;
        var type = c.DataType?.Value;
        if (type == CellValues.InlineString) return c.InlineString?.Text?.Text ?? string.Concat(c.InlineString?.Descendants<Text>().Select(t => t.Text) ?? Array.Empty<string>());
        if (text is null) return null;
        if (type == CellValues.SharedString) return int.TryParse(text, out var i) && i >= 0 && i < strings.Count ? strings[i] : "";
        if (type == CellValues.Boolean) return text == "1";
        if (type == CellValues.Error) return CalcError.FromCode(text) ?? CalcError.Value;
        if (type == CellValues.String) return text;
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : text;
    }

    private static Node? ReadFormula(CellFormula? f, CellRef at, Dictionary<uint, (Node Node, CellRef Origin)> shared)
    {
        if (f is null) return null;
        var text = f.Text;
        if (f.FormulaType?.Value == CellFormulaValues.Shared && f.SharedIndex?.Value is { } si)
        {
            if (!string.IsNullOrEmpty(text) && FormulaParser.TryParse(text, out var master, out _))
            {
                shared[si] = (master!, at);
                return master;
            }
            return shared.TryGetValue(si, out var m) ? FormulaTransform.Shift(m.Node, at.Row - m.Origin.Row, at.Col - m.Origin.Col) : null;
        }
        if (string.IsNullOrEmpty(text)) return null;
        // Fórmula no reconocida: se conserva el valor en caché y se descarta la fórmula.
        return FormulaParser.TryParse(text, out var node, out _) ? node : null;
    }

    private static List<CellStyle> ReadStyles(Stylesheet? ss)
    {
        var result = new List<CellStyle>();
        if (ss?.CellFormats is null) return result;
        var numFmts = ss.NumberingFormats?.Elements<NumberingFormat>()
            .Where(n => n.NumberFormatId?.Value is not null)
            .ToDictionary(n => n.NumberFormatId!.Value, n => n.FormatCode?.Value ?? "General") ?? new();
        var fonts = ss.Fonts?.Elements<Font>().ToList() ?? new();
        var fills = ss.Fills?.Elements<Fill>().ToList() ?? new();
        var borders = ss.Borders?.Elements<Border>().ToList() ?? new();

        foreach (var xf in ss.CellFormats.Elements<CellFormat>())
        {
            var style = CellStyle.Default;
            var numId = xf.NumberFormatId?.Value ?? 0;
            var code = numFmts.TryGetValue(numId, out var custom) ? custom : BuiltInFormats.GetValueOrDefault(numId, "General");
            style = style with { NumberFormat = code };

            if (xf.FontId?.Value is { } fi && fi < fonts.Count)
            {
                var font = fonts[(int)fi];
                style = style with
                {
                    FontFamily = font.FontName?.Val?.Value ?? style.FontFamily,
                    FontSize = font.FontSize?.Val?.Value ?? style.FontSize,
                    Bold = font.Bold is not null && (font.Bold.Val?.Value ?? true),
                    Italic = font.Italic is not null && (font.Italic.Val?.Value ?? true),
                    Underline = font.Underline is not null,
                    Strike = font.Strike is not null && (font.Strike.Val?.Value ?? true),
                    FontColor = ColorOf(font.Color) ?? style.FontColor,
                };
            }
            if (xf.FillId?.Value is { } fl && fl < fills.Count && fills[(int)fl].PatternFill is { } pf && pf.PatternType?.Value == PatternValues.Solid)
                style = style with { Fill = ColorOf(pf.ForegroundColor) ?? ColorOf(pf.BackgroundColor) };
            if (xf.BorderId?.Value is { } bi && bi < borders.Count)
            {
                var b = borders[(int)bi];
                var flags = Borders.None;
                if (b.LeftBorder?.Style?.Value is { } l && l != BorderStyleValues.None) flags |= Borders.Left;
                if (b.RightBorder?.Style?.Value is { } r && r != BorderStyleValues.None) flags |= Borders.Right;
                if (b.TopBorder?.Style?.Value is { } t && t != BorderStyleValues.None) flags |= Borders.Top;
                if (b.BottomBorder?.Style?.Value is { } bo && bo != BorderStyleValues.None) flags |= Borders.Bottom;
                style = style with { Borders = flags, BorderColor = ColorOf(b.BottomBorder?.Color ?? b.TopBorder?.Color) ?? "#000000" };
            }
            if (xf.Alignment is { } al)
            {
                var h = al.Horizontal?.Value;
                var v = al.Vertical?.Value;
                style = style with
                {
                    HAlign = h == HorizontalAlignmentValues.Left ? HAlign.Left : h == HorizontalAlignmentValues.Center || h == HorizontalAlignmentValues.CenterContinuous ? HAlign.Center : h == HorizontalAlignmentValues.Right ? HAlign.Right : HAlign.General,
                    VAlign = v == VerticalAlignmentValues.Center ? VAlign.Center : v == VerticalAlignmentValues.Top ? VAlign.Top : VAlign.Bottom,
                    Wrap = al.WrapText?.Value == true,
                };
            }
            result.Add(style == CellStyle.Default ? CellStyle.Default : style);
        }
        return result;
    }

    private static readonly string[] Indexed =
    {
        "#000000", "#FFFFFF", "#FF0000", "#00FF00", "#0000FF", "#FFFF00", "#FF00FF", "#00FFFF",
        "#000000", "#FFFFFF", "#FF0000", "#00FF00", "#0000FF", "#FFFF00", "#FF00FF", "#00FFFF",
    };

    private static string? ColorOf(ColorType? c)
    {
        if (c?.Rgb?.Value is { Length: >= 6 } rgb) return "#" + rgb[^6..];
        if (c?.Indexed?.Value is { } i && i < Indexed.Length) return Indexed[i];
        if (c?.Theme?.Value is { } theme)
            return theme switch { 0 => "#FFFFFF", 1 => "#000000", 2 => "#E7E6E6", 3 => "#44546A", 4 => "#4472C4", 5 => "#ED7D31", 6 => "#A5A5A5", 7 => "#FFC000", 8 => "#5B9BD5", 9 => "#70AD47", _ => null };
        return null;
    }

    private static ConditionalFormat? ReadConditional(ConditionalFormattingRule rule, RangeRef range, WorksheetPart part)
    {
        var stylesheet = part.GetParentParts().OfType<WorkbookPart>().FirstOrDefault()?.WorkbookStylesPart?.Stylesheet;
        string? fill = "#FFC7CE", font = "#9C0006";
        if (rule.FormatId?.Value is { } dxfId && stylesheet?.DifferentialFormats?.Elements<DifferentialFormat>().ElementAtOrDefault((int)dxfId) is { } dxf)
        {
            fill = ColorOf(dxf.Fill?.PatternFill?.BackgroundColor) ?? ColorOf(dxf.Fill?.PatternFill?.ForegroundColor);
            font = ColorOf(dxf.Font?.Color);
        }
        var formulas = rule.Elements<Formula>().Select(f => double.TryParse(f.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : double.NaN).ToList();
        var type = rule.Type?.Value;
        if (type == ConditionalFormatValues.ColorScale && rule.GetFirstChild<ColorScale>() is { } scale)
        {
            var colors = scale.Elements<Color>().Select(c => ColorOf(c)).ToList();
            return new ConditionalFormat(range, ConditionKind.ColorScale, LowColor: colors.FirstOrDefault() ?? "#F8696B", HighColor: colors.LastOrDefault() ?? "#63BE7B");
        }
        if (type == ConditionalFormatValues.DuplicateValues) return new ConditionalFormat(range, ConditionKind.Duplicate, Fill: fill, FontColor: font);
        if (type == ConditionalFormatValues.ContainsText) return new ConditionalFormat(range, ConditionKind.TextContains, Text: rule.Text?.Value ?? "", Fill: fill, FontColor: font);
        if (type == ConditionalFormatValues.CellIs && formulas.Count > 0 && !double.IsNaN(formulas[0]))
        {
            var op = rule.Operator?.Value;
            var kind = op == ConditionalFormattingOperatorValues.GreaterThan || op == ConditionalFormattingOperatorValues.GreaterThanOrEqual ? ConditionKind.GreaterThan
                : op == ConditionalFormattingOperatorValues.LessThan || op == ConditionalFormattingOperatorValues.LessThanOrEqual ? ConditionKind.LessThan
                : op == ConditionalFormattingOperatorValues.Between ? ConditionKind.Between
                : op == ConditionalFormattingOperatorValues.Equal ? ConditionKind.EqualTo : (ConditionKind?)null;
            if (kind is null) return null;
            return new ConditionalFormat(range, kind.Value, formulas[0], formulas.Count > 1 ? formulas[1] : 0, Fill: fill, FontColor: font);
        }
        return null;
    }

    private static DataValidation? ReadValidation(DocumentFormat.OpenXml.Spreadsheet.DataValidation dv)
    {
        var refs = dv.SequenceOfReferences?.InnerText?.Split(' ').FirstOrDefault();
        if (refs is null || !RangeRef.TryParse(refs, out var range)) return null;
        var f1 = dv.Formula1?.Text ?? "";
        var f2 = dv.Formula2?.Text ?? "";
        double N(string s, double fallback) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : fallback;
        var message = dv.Error?.Value ?? "El valor no es válido para esta celda.";
        var type = dv.Type?.Value;
        if (type == DataValidationValues.List)
            return new DataValidation(range, ValidationKind.List, f1.StartsWith('"') ? f1.Trim('"') : "=" + f1, ErrorMessage: message);
        if (type == DataValidationValues.Whole) return new DataValidation(range, ValidationKind.WholeNumber, Min: N(f1, double.MinValue), Max: N(f2, double.MaxValue), ErrorMessage: message);
        if (type == DataValidationValues.Decimal) return new DataValidation(range, ValidationKind.Decimal, Min: N(f1, double.MinValue), Max: N(f2, double.MaxValue), ErrorMessage: message);
        if (type == DataValidationValues.Date) return new DataValidation(range, ValidationKind.Date, Min: N(f1, double.MinValue), Max: N(f2, double.MaxValue), ErrorMessage: message);
        if (type == DataValidationValues.TextLength) return new DataValidation(range, ValidationKind.TextLength, Min: N(f1, 0), Max: N(f2, double.MaxValue), ErrorMessage: message);
        return null;
    }
}
