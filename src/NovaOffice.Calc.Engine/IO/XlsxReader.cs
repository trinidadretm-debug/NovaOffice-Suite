using System.Globalization;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NovaOffice.Calc.Engine.Formulas;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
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

        ReadNames(wb, wbPart.Workbook?.DefinedNames);
        var date1904 = wbPart.Workbook?.WorkbookProperties?.Date1904?.Value == true;

        for (var i = 0; i < sheetElements.Count; i++)
        {
            if (sheetElements[i].Id?.Value is not { } rid || wbPart.GetPartById(rid) is not WorksheetPart wsPart) continue;
            ReadSheet(wb, wb.Sheets[i], wsPart, strings, styles, date1904);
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

    private static void ReadNames(Workbook wb, DefinedNames? names)
    {
        foreach (var n in names?.Elements<DefinedName>() ?? Enumerable.Empty<DefinedName>())
        {
            var name = n.Name?.Value ?? "";
            var scope = n.LocalSheetId?.Value is { } id && id < wb.Sheets.Count ? wb.Sheets[(int)id] : null;
            if (name.Length == 0 || name == "_xlnm._FilterDatabase") continue;
            var parsed = FormulaParser.TryParse(n.Text, out var node, out _) ? node : null;
            if (name == "_xlnm.Print_Area" && scope is not null && parsed is RangeNode { WholeColumns: false } or RefNode)
                scope!.PrintArea = parsed is RangeNode g ? g.Range : RangeRef.Single(((RefNode)parsed!).Cell);
            else if (parsed is not null && FormulaParser.IsValidName(name) && n.Hidden?.Value != true) wb.Names.Add(new NamedRange(name, parsed, scope?.Name));
            else wb.RawNames.Add((name, scope, n.Text, n.Hidden?.Value == true));
        }
    }

    /// <summary>El formato muestra un día (no sólo una hora o una duración).</summary>
    private static bool ShowsDay(string format) =>
        NumberFormatter.IsDateFormat(format) && System.Text.RegularExpressions.Regex.Replace(format, "\"[^\"]*\"|\\[[^\\]]*\\]", "").IndexOfAny(new[] { 'd', 'y', 'D', 'Y' }) >= 0;

    private static void ReadSheet(Workbook wb, Worksheet sheet, WorksheetPart part, List<string> strings, List<CellStyle> styles, bool date1904)
    {
        // Libros que cuentan los días desde 1904 (Excel de Mac antiguo): se pasan al calendario normal.
        const int Days1904 = 1462;
        var arrays = new List<(CellRef Owner, RangeRef Range)>();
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

        var sharedFormulas = new Dictionary<uint, (Node Node, CellRef Origin, string Text)>();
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
                if (date1904 && cell.Value is double day && ShowsDay(cell.Style.NumberFormat)) cell.Value = day + Days1904;
                cell.Formula = ReadFormula(c.CellFormula, at, sharedFormulas, cell.Value);
                if (cell.Formula is not (null or RawNode) && !Understood(wb, sheet, cell.Formula))
                    cell.Formula = new RawNode(OriginalText(c.CellFormula!, cell.Formula, sharedFormulas), cell.Value);
                if (cell.Formula is not (null or RawNode) && c.CellFormula?.FormulaType?.Value == CellFormulaValues.Array)
                {
                    cell.Array = true;
                    if (c.CellFormula.Reference?.Value is { } block && RangeRef.TryParse(block, out var blockRange) && !blockRange.IsSingleCell) arrays.Add((at, blockRange));
                }
                if (!cell.IsEmpty && at.IsValid) sheet.Set(at, cell);
            }
        }

        // Las demás celdas de una fórmula matricial son su resultado: las volverá a llenar el motor.
        foreach (var (owner, range) in arrays)
        foreach (var at in range.Cells())
            if (at != owner && sheet.Get(at) is { Formula: null } result) result.SpillOwner = owner.Key;

        if (ws.GetFirstChild<SheetProtection>() is { } protection && protection.Sheet?.Value == true)
            sheet.Protection = protection.GetAttributes().ToDictionary(a => a.LocalName, a => a.Value ?? "");

        foreach (var m in ws.GetFirstChild<MergeCells>()?.Elements<MergeCell>() ?? Enumerable.Empty<MergeCell>())
            if (m.Reference?.Value is { } r && RangeRef.TryParse(r, out var range)) sheet.Merges.Add(range);

        if (ws.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.AutoFilter>()?.Reference?.Value is { } af && RangeRef.TryParse(af, out var afRange))
            sheet.Filter = new Engine.AutoFilter(afRange);

        foreach (var cf in ws.Elements<ConditionalFormatting>())
        {
            foreach (var range in Ranges(cf.SequenceOfReferences?.InnerText))
            foreach (var rule in cf.Elements<ConditionalFormattingRule>())
                if (ReadConditional(rule, range, part) is { } format) sheet.ConditionalFormats.Add(format);
        }

        foreach (var dv in ws.GetFirstChild<DataValidations>()?.Elements<DocumentFormat.OpenXml.Spreadsheet.DataValidation>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Spreadsheet.DataValidation>())
            foreach (var range in Ranges(dv.SequenceOfReferences?.InnerText))
                if (ReadValidation(dv, range, date1904 ? Days1904 : 0) is { } v) sheet.Validations.Add(v);

        ReadSparklines(sheet, ws);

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
            foreach (var picture in drawing.Descendants<XDR.Picture>())
            {
                if (picture.BlipFill?.Blip?.Embed?.Value is not { } id || part.DrawingsPart.Parts.FirstOrDefault(p => p.RelationshipId == id).OpenXmlPart is not ImagePart image) continue;
                using var stream = image.GetStream();
                using var bytes = new MemoryStream();
                stream.CopyTo(bytes);
                var anchor = picture.Ancestors<OpenXmlCompositeElement>().FirstOrDefault(a => a is XDR.TwoCellAnchor or XDR.OneCellAnchor or XDR.AbsoluteAnchor);
                var (left, top) = MarkerToPixels(sheet, anchor?.GetFirstChild<XDR.FromMarker>());
                double width, height;
                if (anchor?.GetFirstChild<XDR.ToMarker>() is { } to)
                {
                    var (right, bottom) = MarkerToPixels(sheet, to);
                    (width, height) = (right - left, bottom - top);
                }
                else
                {
                    var extent = anchor?.GetFirstChild<XDR.Extent>();
                    (width, height) = ((extent?.Cx?.Value ?? 0) / 9525.0, (extent?.Cy?.Value ?? 0) / 9525.0);
                }
                sheet.Pictures.Add(new SheetPicture(bytes.ToArray(), image.ContentType, left, top, Math.Max(4, width), Math.Max(4, height),
                    picture.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Imagen"));
            }
        }
    }

    private static IEnumerable<RangeRef> Ranges(string? references)
    {
        foreach (var text in (references ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            if (RangeRef.TryParse(text, out var range)) yield return range;
    }

    /// <summary>La fórmula sólo usa funciones y nombres que NovaCalc sabe calcular.</summary>
    private static bool Understood(Workbook wb, Worksheet sheet, Node formula) =>
        FormulaTransform.Descendants(formula).All(n => n switch
        {
            FuncNode f => Functions.FunctionRegistry.Find(f.Name) is not null,
            NameNode name => wb.FindName(name.Name, sheet) is { } defined && FormulaTransform.Descendants(defined.Formula).All(d => d is not FuncNode g || Functions.FunctionRegistry.Find(g.Name) is not null),
            _ => true,
        });

    private static void ReadSparklines(Worksheet sheet, DocumentFormat.OpenXml.Spreadsheet.Worksheet ws)
    {
        foreach (var group in ws.Descendants<X14.SparklineGroup>())
        {
            var kind = group.Type?.Value == X14.SparklineTypeValues.Column ? SparklineKind.Column
                : group.Type?.Value == X14.SparklineTypeValues.Stacked ? SparklineKind.WinLoss : SparklineKind.Line;
            var color = ColorOf(new Color { Rgb = group.SeriesColor?.Rgb?.Value, Theme = group.SeriesColor?.Theme?.Value }) ?? "#217346";
            foreach (var spark in group.Descendants<X14.Sparkline>())
            {
                if (!CellRef.TryParse(spark.ReferenceSequence?.Text ?? "", out var at) || !FormulaParser.TryParse(spark.Formula?.Text ?? "", out var node, out _) || node is not RangeNode g) continue;
                var other = g.Sheet is not null && !string.Equals(g.Sheet, sheet.Name, StringComparison.OrdinalIgnoreCase) ? g.Sheet : null;
                sheet.Sparklines.Add(new Sparkline(at, g.Range, kind, color, other));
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

    /// <summary>
    /// Texto para guardar igual una fórmula que NovaCalc no sabe calcular. Las funciones nuevas llevan «_xlfn.» delante:
    /// sin él, Excel no las reconoce.
    /// </summary>
    private static string OriginalText(CellFormula f, Node formula, Dictionary<uint, (Node Node, CellRef Origin, string Text)> shared)
    {
        if (!string.IsNullOrEmpty(f.Text)) return f.Text;
        var text = FormulaPrinter.PrintForFile(formula);
        if (f.SharedIndex?.Value is not { } si || !shared.TryGetValue(si, out var master)) return text;
        foreach (var (prefix, name) in System.Text.RegularExpressions.Regex.Matches(master.Text, @"((?:_xlfn\.|_xlws\.)+)([A-Za-z][\w.]*)\(").Select(m => (m.Groups[1].Value, m.Groups[2].Value)).Distinct())
            text = System.Text.RegularExpressions.Regex.Replace(text, @"(?<![\w.])" + System.Text.RegularExpressions.Regex.Escape(name) + @"\(", m => prefix + m.Value, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        return text;
    }

    private static Node? ReadFormula(CellFormula? f, CellRef at, Dictionary<uint, (Node Node, CellRef Origin, string Text)> shared, object? cached)
    {
        if (f is null) return null;
        var text = f.Text;
        if (f.FormulaType?.Value == CellFormulaValues.Shared && f.SharedIndex?.Value is { } si)
        {
            if (!string.IsNullOrEmpty(text) && FormulaParser.TryParse(text, out var master, out _))
            {
                shared[si] = (master!, at, text);
                return master;
            }
            return shared.TryGetValue(si, out var m) ? FormulaTransform.Shift(m.Node, at.Row - m.Origin.Row, at.Col - m.Origin.Col) : null;
        }
        if (string.IsNullOrEmpty(text)) return null;
        // Fórmula no reconocida: se muestra el último valor y se conserva el texto para guardarlo igual.
        return FormulaParser.TryParse(text, out var node, out _) ? node : f.FormulaType?.Value is null || f.FormulaType.Value == CellFormulaValues.Normal ? new RawNode(text, cached) : null;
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
            if (xf.Protection?.Locked?.Value == false) style = style with { Locked = false };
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
            var kind = op == ConditionalFormattingOperatorValues.GreaterThan ? ConditionKind.GreaterThan
                : op == ConditionalFormattingOperatorValues.GreaterThanOrEqual ? ConditionKind.GreaterOrEqual
                : op == ConditionalFormattingOperatorValues.LessThan ? ConditionKind.LessThan
                : op == ConditionalFormattingOperatorValues.LessThanOrEqual ? ConditionKind.LessOrEqual
                : op == ConditionalFormattingOperatorValues.NotEqual ? ConditionKind.NotEqualTo
                : op == ConditionalFormattingOperatorValues.NotBetween ? ConditionKind.NotBetween
                : op == ConditionalFormattingOperatorValues.Between ? ConditionKind.Between
                : op == ConditionalFormattingOperatorValues.Equal ? ConditionKind.EqualTo : (ConditionKind?)null;
            if (kind is null) return null;
            return new ConditionalFormat(range, kind.Value, formulas[0], formulas.Count > 1 ? formulas[1] : 0, Fill: fill, FontColor: font);
        }
        return null;
    }

    private static DataValidation? ReadValidation(DocumentFormat.OpenXml.Spreadsheet.DataValidation dv, RangeRef range, int dayShift)
    {
        var f1 = dv.Formula1?.Text ?? "";
        var f2 = dv.Formula2?.Text ?? "";
        var message = dv.Error?.Value ?? "El valor no es válido para esta celda.";
        var type = dv.Type?.Value;
        if (type == DataValidationValues.List)
            return new DataValidation(range, ValidationKind.List, f1.StartsWith('"') ? f1.Trim('"') : "=" + f1, ErrorMessage: message);
        ValidationKind? kind = type == DataValidationValues.Whole ? ValidationKind.WholeNumber
            : type == DataValidationValues.Decimal || type == DataValidationValues.Time ? ValidationKind.Decimal
            : type == DataValidationValues.Date ? ValidationKind.Date
            : type == DataValidationValues.TextLength ? ValidationKind.TextLength : null;
        if (kind is null || f1.Length == 0) return null;

        // Cada límite puede ser un número o una fórmula (=B1, =HOY()…).
        (double Value, string? Formula) Limit(string s, double missing)
        {
            if (s.Length == 0) return (missing, null);
            if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)) return (missing, s);
            if (type == DataValidationValues.Date) d += dayShift;
            // Así escribe NovaCalc «sin límite».
            return (d <= -1e15 ? double.MinValue : d >= 1e15 ? double.MaxValue : d, null);
        }
        var (min, minFormula) = Limit(f1, double.MinValue);
        var (max, maxFormula) = Limit(f2, double.MaxValue);
        var op = dv.Operator?.Value;
        var o = op == DataValidationOperatorValues.NotBetween ? ValidationOperator.NotBetween
            : op == DataValidationOperatorValues.Equal ? ValidationOperator.Equal
            : op == DataValidationOperatorValues.NotEqual ? ValidationOperator.NotEqual
            : op == DataValidationOperatorValues.GreaterThan ? ValidationOperator.GreaterThan
            : op == DataValidationOperatorValues.LessThan ? ValidationOperator.LessThan
            : op == DataValidationOperatorValues.GreaterThanOrEqual ? ValidationOperator.GreaterOrEqual
            : op == DataValidationOperatorValues.LessThanOrEqual ? ValidationOperator.LessOrEqual : ValidationOperator.Between;
        return new DataValidation(range, kind.Value, "", min, max, message, o, minFormula, maxFormula);
    }
}
