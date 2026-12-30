using System.Globalization;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NovaOffice.Calc.Engine.Formulas;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using A = DocumentFormat.OpenXml.Drawing;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using XM = DocumentFormat.OpenXml.Office.Excel;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace NovaOffice.Calc.Engine.IO;

/// <summary>
/// Guarda un <see cref="Workbook"/> como .xlsx (Office Open XML): valores, fórmulas (en inglés, con
/// valor en caché), estilos, combinadas, anchos, paneles inmovilizados, autofiltro, formato condicional,
/// validación de datos, gráficos (DrawingML) y definiciones de tablas dinámicas.
/// </summary>
public static class XlsxWriter
{
    internal const string PivotNamespace = "urn:novaoffice:calc:pivots";

    public static byte[] ToBytes(Workbook wb, bool asTemplate = false)
    {
        using var ms = new MemoryStream();
        Write(wb, ms, asTemplate);
        return ms.ToArray();
    }

    public static void Write(Workbook wb, Stream output, bool asTemplate = false)
    {
        using var buffer = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(buffer, asTemplate ? SpreadsheetDocumentType.Template : SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            var styles = new StyleTable();
            var strings = new SharedStrings();
            var sheets = new Sheets();
            var workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook(
                new WorkbookProperties { DefaultThemeVersion = 164011 },
                new BookViews(new WorkbookView()),
                sheets);
            wbPart.Workbook = workbook;

            uint sheetId = 1;
            foreach (var sheet in wb.Sheets)
            {
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                WriteWorksheet(wsPart, BuildWorksheet(wsPart, sheet, styles, strings), wb, sheet, styles, strings);
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = sheetId++, Name = sheet.Name });
            }

            var definedNames = new DefinedNames();
            for (var i = 0; i < wb.Sheets.Count; i++)
                if (wb.Sheets[i].Filter is { } f)
                    definedNames.Append(new DefinedName(FormulaPrinter.SheetPrefix(wb.Sheets[i].Name) + Absolute(f.Range))
                    { Name = "_xlnm._FilterDatabase", LocalSheetId = (uint)i, Hidden = true });
            for (var i = 0; i < wb.Sheets.Count; i++)
                if (wb.Sheets[i].PrintArea is { } area)
                    definedNames.Append(new DefinedName(FormulaPrinter.SheetPrefix(wb.Sheets[i].Name) + Absolute(area)) { Name = "_xlnm.Print_Area", LocalSheetId = (uint)i });
            foreach (var n in wb.Names)
            {
                var scope = n.Sheet is null ? -1 : wb.Sheets.FindIndex(s => string.Equals(s.Name, n.Sheet, StringComparison.OrdinalIgnoreCase));
                if (n.Sheet is not null && scope < 0) continue;
                definedNames.Append(new DefinedName(FormulaPrinter.PrintForFile(n.Formula)) { Name = n.Name, LocalSheetId = scope < 0 ? null : (uint)scope });
            }
            foreach (var (name, sheet, text, hidden) in wb.RawNames)
            {
                var scope = sheet is null ? -1 : wb.Sheets.IndexOf(sheet);
                if (sheet is null || scope >= 0) definedNames.Append(new DefinedName(text) { Name = name, LocalSheetId = scope < 0 ? null : (uint)scope, Hidden = hidden ? true : null });
            }
            if (definedNames.HasChildren) workbook.Append(definedNames);
            if (wb.Sheets.Any(s => s.Cells.Any(c => CalcEngine.IsDynamicArray(c.Value.Formula))))
            {
                // Marca que usa Excel 365 para que el resultado crezca o mengüe solo, en vez de ser una matriz fija {=…}.
                using var metadata = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(DynamicArrayMetadata));
                wbPart.AddNewPart<CellMetadataPart>().FeedData(metadata);
            }
            workbook.Append(new CalculationProperties { CalculationId = 191029, FullCalculationOnLoad = true });

            var stylePart = wbPart.AddNewPart<WorkbookStylesPart>();
            stylePart.Stylesheet = styles.Build();
            var stringPart = wbPart.AddNewPart<SharedStringTablePart>();
            stringPart.SharedStringTable = strings.Build();

            if (wb.Pivots.Count > 0)
            {
                var custom = wbPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                var xml = $"<novaPivots xmlns=\"{PivotNamespace}\"><![CDATA[{JsonSerializer.Serialize(wb.Pivots.Select(PivotDto.From).ToList())}]]></novaPivots>";
                using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml));
                custom.FeedData(stream);
            }

            doc.PackageProperties.Title = wb.Title;
            doc.PackageProperties.Creator = wb.Author;
            doc.PackageProperties.Modified = DateTime.UtcNow;
            doc.PackageProperties.Created ??= DateTime.UtcNow;
            workbook.Save();
        }
        buffer.Position = 0;
        buffer.CopyTo(output);
    }

    private const string DynamicArrayMetadata =
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>""";

    internal static string Absolute(RangeRef r) =>
        $"${CellRef.ColumnName(r.Col1)}${r.Row1 + 1}:${CellRef.ColumnName(r.Col2)}${r.Row2 + 1}";

    public static double PixelsToChars(double px) => Math.Round(Math.Max(0, (px - 5) / 7.0), 2);
    public static double CharsToPixels(double chars) => Math.Round(chars * 7.0 + 5);

    private static DocumentFormat.OpenXml.Spreadsheet.Worksheet BuildWorksheet(WorksheetPart part, Worksheet sheet, StyleTable styles, SharedStrings strings)
    {
        var ws = new DocumentFormat.OpenXml.Spreadsheet.Worksheet();
        if (sheet.UsedRange is { } used) ws.Append(new SheetDimension { Reference = used.ToString() });

        var view = new SheetView { WorkbookViewId = 0, ShowGridLines = sheet.ShowGridLines ? null : false };
        if (sheet.FreezeRows > 0 || sheet.FreezeCols > 0)
        {
            view.Append(new Pane
            {
                HorizontalSplit = sheet.FreezeCols > 0 ? sheet.FreezeCols : null,
                VerticalSplit = sheet.FreezeRows > 0 ? sheet.FreezeRows : null,
                TopLeftCell = new CellRef(sheet.FreezeRows, sheet.FreezeCols).ToString(),
                ActivePane = sheet.FreezeRows > 0 && sheet.FreezeCols > 0 ? PaneValues.BottomRight : sheet.FreezeRows > 0 ? PaneValues.BottomLeft : PaneValues.TopRight,
                State = PaneStateValues.Frozen,
            });
        }
        ws.Append(new SheetViews(view));
        ws.Append(new SheetFormatProperties { DefaultRowHeight = 16.5 });

        if (sheet.ColumnWidths.Count > 0)
        {
            var cols = new Columns();
            foreach (var (col, px) in sheet.ColumnWidths.OrderBy(k => k.Key))
                cols.Append(new Column { Min = (uint)col + 1, Max = (uint)col + 1, Width = PixelsToChars(px), CustomWidth = true });
            ws.Append(cols);
        }

        // Las filas no se construyen aquí: se escriben en flujo en WriteWorksheet (mucho menos memoria y tiempo
        // con hojas grandes). Aquí sólo queda el marcador de su posición dentro de la hoja.
        ws.Append(new SheetData());

        if (sheet.Protection is { } protection)
        {
            var element = new SheetProtection();
            foreach (var (name, value) in protection) element.SetAttribute(new OpenXmlAttribute(name, "", value));
            ws.Append(element);
        }

        if (sheet.Filter is { } filter) ws.Append(new DocumentFormat.OpenXml.Spreadsheet.AutoFilter { Reference = filter.Range.ToString() });

        if (sheet.Merges.Count > 0)
        {
            var merges = new MergeCells { Count = (uint)sheet.Merges.Count };
            foreach (var m in sheet.Merges) merges.Append(new MergeCell { Reference = m.ToString() });
            ws.Append(merges);
        }

        var priority = 1;
        foreach (var cf in sheet.ConditionalFormats) ws.Append(BuildConditional(cf, styles, ref priority));

        if (sheet.Validations.Count > 0)
        {
            var dvs = new DataValidations { Count = (uint)sheet.Validations.Count };
            foreach (var dv in sheet.Validations) dvs.Append(BuildValidation(dv));
            ws.Append(dvs);
        }

        ws.Append(new PageMargins { Left = 0.7, Right = 0.7, Top = 0.75, Bottom = 0.75, Header = 0.3, Footer = 0.3 });

        if (sheet.Charts.Count > 0 || sheet.Pictures.Count > 0)
        {
            var drawingPart = part.AddNewPart<DrawingsPart>();
            drawingPart.WorksheetDrawing = new XDR.WorksheetDrawing();
            uint id = 2;
            foreach (var chart in sheet.Charts) AddChart(drawingPart, sheet, chart, id++);
            foreach (var picture in sheet.Pictures) AddPicture(drawingPart, sheet, picture, id++);
            ws.Append(new Drawing { Id = part.GetIdOfPart(drawingPart) });
        }
        if (sheet.Sparklines.Count > 0) ws.Append(BuildSparklines(sheet));
        return ws;
    }

    private static WorksheetExtensionList BuildSparklines(Worksheet sheet)
    {
        var groups = new X14.SparklineGroups();
        groups.AddNamespaceDeclaration("xm", "http://schemas.microsoft.com/office/excel/2006/main");
        foreach (var same in sheet.Sparklines.GroupBy(k => (k.Kind, k.Color)))
        {
            var group = new X14.SparklineGroup
            {
                DisplayEmptyCellsAs = X14.DisplayBlanksAsValues.Gap,
                Type = same.Key.Kind switch { SparklineKind.Column => X14.SparklineTypeValues.Column, SparklineKind.WinLoss => X14.SparklineTypeValues.Stacked, _ => null },
            };
            string Rgb(string hex) => "FF" + hex.TrimStart('#').ToUpperInvariant();
            group.Append(new X14.SeriesColor { Rgb = Rgb(same.Key.Color) }, new X14.NegativeColor { Rgb = "FFC00000" });
            group.Append(new X14.Sparklines(same.Select(k => new X14.Sparkline(
                new XM.Formula(FormulaPrinter.SheetPrefix(k.DataSheet ?? sheet.Name) + k.Data),
                new XM.ReferenceSequence(k.Cell.ToString())))));
            groups.Append(group);
        }
        var extension = new WorksheetExtension(groups) { Uri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" };
        extension.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
        return new WorksheetExtensionList(extension);
    }

    private static void AddPicture(DrawingsPart drawingPart, Worksheet sheet, SheetPicture picture, uint id)
    {
        var image = drawingPart.AddNewPart<ImagePart>(picture.ContentType, "rIdImg" + id);
        using (var stream = new MemoryStream(picture.Bytes)) image.FeedData(stream);
        var (c1, co1) = PixelToColumn(sheet, picture.Left);
        var (r1, ro1) = PixelToRow(sheet, picture.Top);
        var (c2, co2) = PixelToColumn(sheet, picture.Left + picture.Width);
        var (r2, ro2) = PixelToRow(sheet, picture.Top + picture.Height);
        (drawingPart.WorksheetDrawing ??= new XDR.WorksheetDrawing()).Append(new XDR.TwoCellAnchor(
            new XDR.FromMarker(new XDR.ColumnId(c1.ToString()), new XDR.ColumnOffset(co1.ToString()), new XDR.RowId(r1.ToString()), new XDR.RowOffset(ro1.ToString())),
            new XDR.ToMarker(new XDR.ColumnId(c2.ToString()), new XDR.ColumnOffset(co2.ToString()), new XDR.RowId(r2.ToString()), new XDR.RowOffset(ro2.ToString())),
            new XDR.Picture(
                new XDR.NonVisualPictureProperties(
                    new XDR.NonVisualDrawingProperties { Id = id, Name = picture.Name },
                    new XDR.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true })),
                new XDR.BlipFill(new A.Blip { Embed = "rIdImg" + id }, new A.Stretch(new A.FillRectangle())),
                new XDR.ShapeProperties(
                    new A.Transform2D(new A.Offset { X = (long)(picture.Left * 9525), Y = (long)(picture.Top * 9525) }, new A.Extents { Cx = (long)(picture.Width * 9525), Cy = (long)(picture.Height * 9525) }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })),
            new XDR.ClientData()));
    }

    /// <summary>
    /// Escribe la hoja: los elementos pequeños tal cual y las filas en flujo con OpenXmlWriter, sin
    /// construir en memoria el árbol XML de todas las celdas.
    /// </summary>
    private static void WriteWorksheet(WorksheetPart part, DocumentFormat.OpenXml.Spreadsheet.Worksheet skeleton, Workbook wb, Worksheet sheet, StyleTable styles, SharedStrings strings)
    {
        using var writer = OpenXmlWriter.Create(part);
        writer.WriteStartDocument();
        writer.WriteStartElement(new DocumentFormat.OpenXml.Spreadsheet.Worksheet(), Array.Empty<OpenXmlAttribute>(),
            new[] { new KeyValuePair<string, string>("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships") });
        foreach (var child in skeleton.ChildElements)
        {
            if (child is not SheetData)
            {
                writer.WriteElement(child);
                continue;
            }
            writer.WriteStartElement(new SheetData());
            var byRow = new SortedDictionary<int, List<(CellRef Ref, Cell Cell)>>();
            foreach (var (cellRef, cell) in sheet.Cells)
            {
                if (!byRow.TryGetValue(cellRef.Row, out var list)) byRow[cellRef.Row] = list = new List<(CellRef, Cell)>();
                list.Add((cellRef, cell));
            }
            foreach (var r in sheet.RowHeights.Keys.Concat(sheet.HiddenRows))
                if (!byRow.ContainsKey(r)) byRow[r] = new List<(CellRef, Cell)>();
            foreach (var (r, cells) in byRow)
            {
                var row = new Row { RowIndex = (uint)r + 1 };
                if (sheet.RowHeights.TryGetValue(r, out var h)) { row.Height = Math.Round(h * 72 / 96, 2); row.CustomHeight = true; }
                if (sheet.HiddenRows.Contains(r)) row.Hidden = true;
                writer.WriteStartElement(row);
                cells.Sort((a, b) => a.Ref.Col.CompareTo(b.Ref.Col));
                foreach (var (cellRef, cell) in cells) writer.WriteElement(BuildCell(wb, sheet, cellRef, cell, styles, strings));
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.Close();
    }

    private static DocumentFormat.OpenXml.Spreadsheet.Cell BuildCell(Workbook wb, Worksheet sheet, CellRef cellRef, Cell cell, StyleTable styles, SharedStrings strings)
    {
        var x = new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = cellRef.ToString() };
        var styleIndex = styles.Index(cell.Style);
        if (styleIndex > 0) x.StyleIndex = styleIndex;
        if (cell.Formula is not null)
        {
            var formula = new CellFormula(FormulaPrinter.PrintForFile(cell.Formula));
            var dynamic = CalcEngine.IsDynamicArray(cell.Formula);
            if (cell.Array || dynamic)
            {
                formula.FormulaType = CellFormulaValues.Array;
                formula.Reference = (wb.Engine.SpillRange(sheet, cellRef) ?? RangeRef.Single(cellRef)).ToString();
                if (dynamic) x.CellMetaIndex = 1;
            }
            x.Append(formula);
        }

        switch (cell.Value)
        {
            case double d:
                x.Append(new CellValue(d.ToString("R", CultureInfo.InvariantCulture)));
                break;
            case string s when cell.Formula is not null:
                x.DataType = CellValues.String;
                x.Append(new CellValue(s));
                break;
            case string s:
                x.DataType = CellValues.SharedString;
                x.Append(new CellValue(strings.Index(s).ToString(CultureInfo.InvariantCulture)));
                break;
            case bool b:
                x.DataType = CellValues.Boolean;
                x.Append(new CellValue(b ? "1" : "0"));
                break;
            case CalcError e:
                x.DataType = CellValues.Error;
                x.Append(new CellValue(e.Code));
                break;
        }
        return x;
    }

    private static ConditionalFormatting BuildConditional(ConditionalFormat cf, StyleTable styles, ref int priority)
    {
        var formatting = new ConditionalFormatting { SequenceOfReferences = new ListValue<StringValue> { InnerText = cf.Range.ToString() } };
        var rule = new ConditionalFormattingRule { Priority = priority++ };
        var first = cf.Range.TopLeft.ToString();
        string F(double v) => v.ToString("R", CultureInfo.InvariantCulture);
        switch (cf.Kind)
        {
            case ConditionKind.ColorScale:
                rule.Type = ConditionalFormatValues.ColorScale;
                rule.Append(new ColorScale(
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                    new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                    new Color { Rgb = "FF" + cf.LowColor.TrimStart('#') },
                    new Color { Rgb = "FF" + cf.HighColor.TrimStart('#') }));
                break;
            case ConditionKind.Duplicate:
                rule.Type = ConditionalFormatValues.DuplicateValues;
                rule.FormatId = styles.Dxf(cf.Fill, cf.FontColor);
                break;
            case ConditionKind.TextContains:
                rule.Type = ConditionalFormatValues.ContainsText;
                rule.Operator = ConditionalFormattingOperatorValues.ContainsText;
                rule.Text = cf.Text;
                rule.FormatId = styles.Dxf(cf.Fill, cf.FontColor);
                rule.Append(new Formula($"NOT(ISERROR(SEARCH(\"{cf.Text.Replace("\"", "\"\"")}\",{first})))"));
                break;
            default:
                rule.Type = ConditionalFormatValues.CellIs;
                rule.FormatId = styles.Dxf(cf.Fill, cf.FontColor);
                rule.Operator = cf.Kind switch
                {
                    ConditionKind.GreaterThan => ConditionalFormattingOperatorValues.GreaterThan,
                    ConditionKind.LessThan => ConditionalFormattingOperatorValues.LessThan,
                    ConditionKind.Between => ConditionalFormattingOperatorValues.Between,
                    ConditionKind.GreaterOrEqual => ConditionalFormattingOperatorValues.GreaterThanOrEqual,
                    ConditionKind.LessOrEqual => ConditionalFormattingOperatorValues.LessThanOrEqual,
                    ConditionKind.NotEqualTo => ConditionalFormattingOperatorValues.NotEqual,
                    ConditionKind.NotBetween => ConditionalFormattingOperatorValues.NotBetween,
                    _ => ConditionalFormattingOperatorValues.Equal,
                };
                rule.Append(new Formula(F(cf.Value1)));
                if (cf.Kind is ConditionKind.Between or ConditionKind.NotBetween) rule.Append(new Formula(F(cf.Value2)));
                break;
        }
        formatting.Append(rule);
        return formatting;
    }

    private static DocumentFormat.OpenXml.Spreadsheet.DataValidation BuildValidation(DataValidation dv)
    {
        var x = new DocumentFormat.OpenXml.Spreadsheet.DataValidation
        {
            SequenceOfReferences = new ListValue<StringValue> { InnerText = dv.Range.ToString() },
            AllowBlank = true,
            ShowErrorMessage = true,
            ErrorTitle = "NovaCalc",
            Error = dv.ErrorMessage,
        };
        string F(double v) => v.ToString("R", CultureInfo.InvariantCulture);
        switch (dv.Kind)
        {
            case ValidationKind.List:
                x.Type = DataValidationValues.List;
                x.Append(new Formula1(dv.ListSource.StartsWith('=') ? dv.ListSource[1..] : "\"" + dv.ListSource.Replace("\"", "") + "\""));
                break;
            default:
                x.Type = dv.Kind switch
                {
                    ValidationKind.WholeNumber => DataValidationValues.Whole,
                    ValidationKind.Date => DataValidationValues.Date,
                    ValidationKind.TextLength => DataValidationValues.TextLength,
                    _ => DataValidationValues.Decimal,
                };
                x.Operator = dv.Operator switch
                {
                    ValidationOperator.NotBetween => DataValidationOperatorValues.NotBetween,
                    ValidationOperator.Equal => DataValidationOperatorValues.Equal,
                    ValidationOperator.NotEqual => DataValidationOperatorValues.NotEqual,
                    ValidationOperator.GreaterThan => DataValidationOperatorValues.GreaterThan,
                    ValidationOperator.LessThan => DataValidationOperatorValues.LessThan,
                    ValidationOperator.GreaterOrEqual => DataValidationOperatorValues.GreaterThanOrEqual,
                    ValidationOperator.LessOrEqual => DataValidationOperatorValues.LessThanOrEqual,
                    _ => DataValidationOperatorValues.Between,
                };
                x.Append(new Formula1(dv.MinFormula ?? F(dv.Min == double.MinValue ? -1e15 : dv.Min)));
                if (dv.Operator is ValidationOperator.Between or ValidationOperator.NotBetween)
                    x.Append(new Formula2(dv.MaxFormula ?? F(dv.Max == double.MaxValue ? 1e15 : dv.Max)));
                break;
        }
        return x;
    }

    // ─────────────────────────────── Gráficos ───────────────────────────────

    private static (int Col, long Offset) PixelToColumn(Worksheet sheet, double px)
    {
        var col = 0;
        while (px >= sheet.ColumnWidth(col) && col < CellRef.MaxCols - 1) { px -= sheet.ColumnWidth(col); col++; }
        return (col, (long)(px * 9525));
    }

    private static (int Row, long Offset) PixelToRow(Worksheet sheet, double px)
    {
        var row = 0;
        while (px >= sheet.RowHeight(row) && row < CellRef.MaxRows - 1) { px -= Math.Max(1, sheet.RowHeight(row)); row++; }
        return (row, (long)(px * 9525));
    }

    private static void AddChart(DrawingsPart drawingPart, Worksheet sheet, ChartModel chart, uint id)
    {
        var chartPart = drawingPart.AddNewPart<ChartPart>();
        chartPart.ChartSpace = ChartXml.Build(sheet, chart);

        var (c1, co1) = PixelToColumn(sheet, chart.Left);
        var (r1, ro1) = PixelToRow(sheet, chart.Top);
        var (c2, co2) = PixelToColumn(sheet, chart.Left + chart.Width);
        var (r2, ro2) = PixelToRow(sheet, chart.Top + chart.Height);

        var anchor = new XDR.TwoCellAnchor(
            new XDR.FromMarker(new XDR.ColumnId(c1.ToString()), new XDR.ColumnOffset(co1.ToString()), new XDR.RowId(r1.ToString()), new XDR.RowOffset(ro1.ToString())),
            new XDR.ToMarker(new XDR.ColumnId(c2.ToString()), new XDR.ColumnOffset(co2.ToString()), new XDR.RowId(r2.ToString()), new XDR.RowOffset(ro2.ToString())),
            new XDR.GraphicFrame(
                new XDR.NonVisualGraphicFrameProperties(
                    new XDR.NonVisualDrawingProperties { Id = id, Name = $"Gráfico {id - 1}" },
                    new XDR.NonVisualGraphicFrameDrawingProperties()),
                new XDR.Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
                new A.Graphic(new A.GraphicData(new C.ChartReference { Id = drawingPart.GetIdOfPart(chartPart) })
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }))
            { Macro = "" },
            new XDR.ClientData());
        (drawingPart.WorksheetDrawing ??= new XDR.WorksheetDrawing()).Append(anchor);
    }

    // ─────────────────────────────── Estilos ───────────────────────────────

    private sealed class StyleTable
    {
        private readonly List<(string Family, double Size, bool B, bool I, bool U, bool S, string Color)> _fonts = new() { ("Calibri", 11, false, false, false, false, "#000000") };
        private readonly List<string?> _fills = new() { null, "gray125" };
        private readonly List<(Borders Borders, string Color)> _borders = new() { (Borders.None, "#000000") };
        private readonly Dictionary<string, uint> _numFmts = new();
        private readonly List<(uint Font, uint Fill, uint Border, uint NumFmt, CellStyle Style)> _xfs = new();
        private readonly Dictionary<CellStyle, uint> _index = new();
        private readonly List<(string? Fill, string? Font)> _dxfs = new();

        private static readonly Dictionary<string, uint> BuiltIn = new()
        {
            ["General"] = 0, ["0"] = 1, ["0.00"] = 2, ["#,##0"] = 3, ["#,##0.00"] = 4, ["0%"] = 9, ["0.00%"] = 10, ["0.00E+00"] = 11, ["@"] = 49,
        };

        public StyleTable() => Index(CellStyle.Default);

        public uint Index(CellStyle style)
        {
            if (_index.TryGetValue(style, out var i)) return i;
            var font = (style.FontFamily, style.FontSize, style.Bold, style.Italic, style.Underline, style.Strike, style.FontColor);
            var fontId = _fonts.IndexOf(font);
            if (fontId < 0) { _fonts.Add(font); fontId = _fonts.Count - 1; }
            var fillId = style.Fill is null ? 0 : _fills.IndexOf(style.Fill);
            if (fillId < 0) { _fills.Add(style.Fill); fillId = _fills.Count - 1; }
            var border = (style.Borders, style.BorderColor);
            var borderId = style.Borders == Borders.None ? 0 : _borders.IndexOf(border);
            if (borderId < 0) { _borders.Add(border); borderId = _borders.Count - 1; }
            if (!BuiltIn.TryGetValue(style.NumberFormat, out var numFmt) && !_numFmts.TryGetValue(style.NumberFormat, out numFmt))
            {
                numFmt = 164 + (uint)_numFmts.Count;
                _numFmts[style.NumberFormat] = numFmt;
            }
            _xfs.Add(((uint)fontId, (uint)fillId, (uint)borderId, numFmt, style));
            i = (uint)_xfs.Count - 1;
            _index[style] = i;
            return i;
        }

        public uint Dxf(string? fill, string? font)
        {
            _dxfs.Add((fill, font));
            return (uint)_dxfs.Count - 1;
        }

        private static string Argb(string hex) => "FF" + hex.TrimStart('#').ToUpperInvariant();

        public Stylesheet Build()
        {
            var sheet = new Stylesheet();
            if (_numFmts.Count > 0)
            {
                var nf = new NumberingFormats { Count = (uint)_numFmts.Count };
                foreach (var (code, id) in _numFmts) nf.Append(new NumberingFormat { NumberFormatId = id, FormatCode = code });
                sheet.Append(nf);
            }

            var fonts = new Fonts { Count = (uint)_fonts.Count };
            foreach (var f in _fonts)
            {
                var font = new Font();
                if (f.B) font.Append(new Bold());
                if (f.I) font.Append(new Italic());
                if (f.S) font.Append(new Strike());
                if (f.U) font.Append(new Underline());
                font.Append(new FontSize { Val = f.Size });
                font.Append(new Color { Rgb = Argb(f.Color) });
                font.Append(new FontName { Val = f.Family });
                font.Append(new FontFamilyNumbering { Val = 2 });
                fonts.Append(font);
            }
            sheet.Append(fonts);

            var fills = new Fills { Count = (uint)_fills.Count };
            fills.Append(new Fill(new PatternFill { PatternType = PatternValues.None }));
            fills.Append(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            foreach (var color in _fills.Skip(2))
                fills.Append(new Fill(new PatternFill(new ForegroundColor { Rgb = Argb(color!) }, new BackgroundColor { Indexed = 64 }) { PatternType = PatternValues.Solid }));
            sheet.Append(fills);

            var borders = new DocumentFormat.OpenXml.Spreadsheet.Borders { Count = (uint)_borders.Count };
            foreach (var (b, color) in _borders)
            {
                T Side<T>(bool on) where T : BorderPropertiesType, new() =>
                    on ? new T { Style = BorderStyleValues.Thin, Color = new Color { Rgb = Argb(color) } } : new T();
                borders.Append(new Border(
                    Side<LeftBorder>(b.HasFlag(Engine.Borders.Left)), Side<RightBorder>(b.HasFlag(Engine.Borders.Right)),
                    Side<TopBorder>(b.HasFlag(Engine.Borders.Top)), Side<BottomBorder>(b.HasFlag(Engine.Borders.Bottom)), new DiagonalBorder()));
            }
            sheet.Append(borders);

            sheet.Append(new CellStyleFormats(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 });

            var xfs = new CellFormats { Count = (uint)_xfs.Count };
            foreach (var (font, fill, border, numFmt, style) in _xfs)
            {
                var xf = new CellFormat
                {
                    NumberFormatId = numFmt, FontId = font, FillId = fill, BorderId = border, FormatId = 0,
                    ApplyNumberFormat = numFmt != 0 ? true : null, ApplyFont = font != 0 ? true : null,
                    ApplyFill = fill != 0 ? true : null, ApplyBorder = border != 0 ? true : null,
                };
                if (style.HAlign != HAlign.General || style.VAlign != VAlign.Bottom || style.Wrap)
                {
                    xf.ApplyAlignment = true;
                    xf.Append(new Alignment
                    {
                        Horizontal = style.HAlign switch
                        {
                            HAlign.Left => HorizontalAlignmentValues.Left, HAlign.Center => HorizontalAlignmentValues.Center,
                            HAlign.Right => HorizontalAlignmentValues.Right, _ => null,
                        },
                        Vertical = style.VAlign switch { VAlign.Center => VerticalAlignmentValues.Center, VAlign.Top => VerticalAlignmentValues.Top, _ => null },
                        WrapText = style.Wrap ? true : null,
                    });
                }
                if (!style.Locked)
                {
                    xf.ApplyProtection = true;
                    xf.Append(new Protection { Locked = false });
                }
                xfs.Append(xf);
            }
            sheet.Append(xfs);
            sheet.Append(new CellStyles(new DocumentFormat.OpenXml.Spreadsheet.CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });

            var dxfs = new DifferentialFormats { Count = (uint)_dxfs.Count };
            foreach (var (fill, font) in _dxfs)
            {
                var dxf = new DifferentialFormat();
                if (font is not null) dxf.Append(new Font(new Color { Rgb = Argb(font) }));
                if (fill is not null) dxf.Append(new Fill(new PatternFill(new BackgroundColor { Rgb = Argb(fill) })));
                dxfs.Append(dxf);
            }
            sheet.Append(dxfs);
            return sheet;
        }
    }

    private sealed class SharedStrings
    {
        private readonly Dictionary<string, int> _index = new(StringComparer.Ordinal);
        private readonly List<string> _items = new();

        public int Index(string s)
        {
            if (_index.TryGetValue(s, out var i)) return i;
            _items.Add(s);
            return _index[s] = _items.Count - 1;
        }

        public SharedStringTable Build()
        {
            var table = new SharedStringTable { Count = (uint)_items.Count, UniqueCount = (uint)_items.Count };
            foreach (var s in _items)
                table.Append(new SharedStringItem(new Text(s) { Space = SpaceProcessingModeValues.Preserve }));
            return table;
        }
    }
}

/// <summary>Representación JSON de una tabla dinámica dentro del .xlsx.</summary>
internal sealed record PivotDto(string SourceSheet, string Source, int RowField, int? ColumnField, int ValueField, string Aggregate, string TargetSheet)
{
    public static PivotDto From(PivotDefinition p) =>
        new(p.SourceSheet, p.Source.ToString(), p.RowField, p.ColumnField, p.ValueField, p.Aggregate.ToString(), p.TargetSheet);

    public PivotDefinition ToDefinition() =>
        new(SourceSheet, RangeRef.Parse(Source), RowField, ColumnField, ValueField, Enum.Parse<Engine.Aggregate>(Aggregate), TargetSheet);
}
