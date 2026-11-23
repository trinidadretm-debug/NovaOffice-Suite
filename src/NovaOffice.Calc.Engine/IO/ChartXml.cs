using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Calc.Engine.Formulas;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using A = DocumentFormat.OpenXml.Drawing;

namespace NovaOffice.Calc.Engine.IO;

/// <summary>Serie de un gráfico con su rango de origen.</summary>
public sealed record ChartSeries(string Name, IReadOnlyList<double?> Values, RangeRef ValuesRange, CellRef? NameCell);

/// <summary>Datos de un gráfico: categorías y series, interpretados como Excel a partir del rango.</summary>
public sealed record ChartData(IReadOnlyList<string> Categories, IReadOnlyList<ChartSeries> Series, RangeRef? CategoryRange)
{
    /// <summary>
    /// La primera fila son nombres de serie si contiene texto; la primera columna son categorías si contiene texto
    /// (o si la primera fila tiene encabezado en esa columna). Cada columna restante es una serie.
    /// </summary>
    public static ChartData Extract(Worksheet sheet, RangeRef range)
    {
        object? V(int r, int c) => sheet.ValueAt(new CellRef(r, c));
        var headerRow = Enumerable.Range(range.Col1, range.Cols).Any(c => V(range.Row1, c) is string) && range.Rows > 1;
        var firstDataRow = headerRow ? range.Row1 + 1 : range.Row1;
        var categoryCol = range.Cols > 1 && Enumerable.Range(firstDataRow, range.Row2 - firstDataRow + 1).Any(r => V(r, range.Col1) is string);

        var categories = new List<string>();
        for (var r = firstDataRow; r <= range.Row2; r++)
            categories.Add(categoryCol ? SheetOps.DisplayText(sheet, new CellRef(r, range.Col1)) : (r - firstDataRow + 1).ToString(CultureInfo.InvariantCulture));

        var series = new List<ChartSeries>();
        for (var c = categoryCol ? range.Col1 + 1 : range.Col1; c <= range.Col2; c++)
        {
            var values = new List<double?>();
            for (var r = firstDataRow; r <= range.Row2; r++) values.Add(V(r, c) as double?);
            var name = headerRow ? SheetOps.DisplayText(sheet, new CellRef(range.Row1, c)) : $"Serie {series.Count + 1}";
            series.Add(new ChartSeries(name, values, new RangeRef(firstDataRow, c, range.Row2, c), headerRow ? new CellRef(range.Row1, c) : null));
        }
        var catRange = categoryCol ? new RangeRef(firstDataRow, range.Col1, range.Row2, range.Col1) : (RangeRef?)null;
        return new ChartData(categories, series, catRange);
    }
}

internal static class ChartXml
{
    private static readonly string[] Palette = { "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "264478", "9E480E" };

    public static C.ChartSpace Build(Worksheet sheet, ChartModel model)
    {
        var data = ChartData.Extract(sheet, model.Data);
        string Ref(RangeRef r) => FormulaPrinter.SheetPrefix(sheet.Name) + XlsxWriter.Absolute(r);

        var plotArea = new C.PlotArea(new C.Layout());
        const uint catAxis = 50010, valAxis = 50020;
        OpenXmlCompositeElement chartElement = model.Kind switch
        {
            ChartKind.Column or ChartKind.Bar => new C.BarChart(
                new C.BarDirection { Val = model.Kind == ChartKind.Bar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                new C.BarGrouping { Val = C.BarGroupingValues.Clustered },
                new C.VaryColors { Val = false }),
            ChartKind.Line => new C.LineChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false }),
            ChartKind.Area => new C.AreaChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false }),
            ChartKind.Pie => new C.PieChart(new C.VaryColors { Val = true }),
            _ => new C.ScatterChart(new C.ScatterStyle { Val = C.ScatterStyleValues.LineMarker }, new C.VaryColors { Val = false }),
        };

        var index = 0u;
        foreach (var s in data.Series)
        {
            var color = Palette[index % Palette.Length];
            var tx = s.NameCell is { } nc
                ? new C.SeriesText(new C.StringReference(new C.Formula(Ref(RangeRef.Single(nc))), StrCache(new[] { s.Name })))
                : new C.SeriesText(new C.NumericValue(s.Name));
            var props = model.Kind is ChartKind.Line or ChartKind.Scatter
                ? new C.ChartShapeProperties(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = color })) { Width = 28575 })
                : new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = color }));

            OpenXmlCompositeElement ser = model.Kind switch
            {
                ChartKind.Column or ChartKind.Bar => new C.BarChartSeries(new C.Index { Val = index }, new C.Order { Val = index }, tx, props, new C.InvertIfNegative { Val = false }),
                ChartKind.Line => new C.LineChartSeries(new C.Index { Val = index }, new C.Order { Val = index }, tx, props, new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Circle })),
                ChartKind.Area => new C.AreaChartSeries(new C.Index { Val = index }, new C.Order { Val = index }, tx, props),
                ChartKind.Pie => new C.PieChartSeries(new C.Index { Val = index }, new C.Order { Val = index }, tx),
                _ => new C.ScatterChartSeries(new C.Index { Val = index }, new C.Order { Val = index }, tx, props, new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Circle })),
            };

            var values = new C.NumberReference(new C.Formula(Ref(s.ValuesRange)), NumCache(s.Values));
            if (model.Kind == ChartKind.Scatter)
            {
                if (data.CategoryRange is { } cr)
                    ser.Append(new C.XValues(new C.NumberReference(new C.Formula(Ref(cr)), NumCache(data.Categories.Select(c => double.TryParse(c, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : (double?)null).ToList()))));
                ser.Append(new C.YValues(values));
                ser.Append(new C.Smooth { Val = false });
            }
            else
            {
                if (data.CategoryRange is { } cr)
                    ser.Append(new C.CategoryAxisData(new C.StringReference(new C.Formula(Ref(cr)), StrCache(data.Categories))));
                ser.Append(new C.Values(values));
                if (model.Kind == ChartKind.Line) ser.Append(new C.Smooth { Val = false });
            }
            chartElement.Append(ser);
            index++;
        }

        if (model.Kind == ChartKind.Pie)
        {
            chartElement.Append(new C.FirstSliceAngle { Val = 0 });
            plotArea.Append(chartElement);
        }
        else
        {
            if (model.Kind is ChartKind.Column or ChartKind.Bar) chartElement.Append(new C.GapWidth { Val = 150 });
            if (model.Kind == ChartKind.Line) chartElement.Append(new C.ShowMarker { Val = true });
            chartElement.Append(new C.AxisId { Val = catAxis });
            chartElement.Append(new C.AxisId { Val = valAxis });
            plotArea.Append(chartElement);

            var horizontal = model.Kind == ChartKind.Bar;
            if (model.Kind == ChartKind.Scatter)
                plotArea.Append(ValueAxis(catAxis, valAxis, C.AxisPositionValues.Bottom, gridlines: false));
            else
                plotArea.Append(new C.CategoryAxis(
                    new C.AxisId { Val = catAxis }, new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
                    new C.Delete { Val = false }, new C.AxisPosition { Val = horizontal ? C.AxisPositionValues.Left : C.AxisPositionValues.Bottom },
                    new C.NumberingFormat { FormatCode = "General", SourceLinked = true },
                    new C.MajorTickMark { Val = C.TickMarkValues.Outside }, new C.MinorTickMark { Val = C.TickMarkValues.None },
                    new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
                    new C.CrossingAxis { Val = valAxis }, new C.Crosses { Val = C.CrossesValues.AutoZero },
                    new C.AutoLabeled { Val = true }, new C.LabelAlignment { Val = C.LabelAlignmentValues.Center },
                    new C.LabelOffset { Val = 100 }, new C.NoMultiLevelLabels { Val = false }));
            plotArea.Append(ValueAxis(valAxis, catAxis, horizontal ? C.AxisPositionValues.Bottom : C.AxisPositionValues.Left, gridlines: true));
        }

        var chart = new C.Chart();
        if (model.Title.Length > 0)
        {
            chart.Append(new C.Title(
                new C.ChartText(new C.RichText(new A.BodyProperties(), new A.ListStyle(),
                    new A.Paragraph(new A.Run(new A.RunProperties { Language = "es-DO", FontSize = 1400, Bold = true }, new A.Text(model.Title))))),
                new C.Overlay { Val = false }));
            chart.Append(new C.AutoTitleDeleted { Val = false });
        }
        else chart.Append(new C.AutoTitleDeleted { Val = true });
        chart.Append(plotArea);
        if (model.ShowLegend)
            chart.Append(new C.Legend(new C.LegendPosition { Val = C.LegendPositionValues.Bottom }, new C.Overlay { Val = false }));
        chart.Append(new C.PlotVisibleOnly { Val = true });
        chart.Append(new C.DisplayBlanksAs { Val = C.DisplayBlanksAsValues.Gap });

        var space = new C.ChartSpace(new C.EditingLanguage { Val = "es-DO" }, new C.RoundedCorners { Val = false }, chart);
        space.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
        space.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        space.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        return space;
    }

    private static C.ValueAxis ValueAxis(uint id, uint cross, C.AxisPositionValues position, bool gridlines)
    {
        var axis = new C.ValueAxis(
            new C.AxisId { Val = id }, new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
            new C.Delete { Val = false }, new C.AxisPosition { Val = position });
        if (gridlines) axis.Append(new C.MajorGridlines());
        axis.Append(new C.NumberingFormat { FormatCode = "General", SourceLinked = true },
            new C.MajorTickMark { Val = C.TickMarkValues.Outside }, new C.MinorTickMark { Val = C.TickMarkValues.None },
            new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
            new C.CrossingAxis { Val = cross }, new C.Crosses { Val = C.CrossesValues.AutoZero },
            new C.CrossBetween { Val = C.CrossBetweenValues.Between });
        return axis;
    }

    private static C.StringCache StrCache(IReadOnlyList<string> values)
    {
        var cache = new C.StringCache(new C.PointCount { Val = (uint)values.Count });
        for (var i = 0; i < values.Count; i++) cache.Append(new C.StringPoint(new C.NumericValue(values[i])) { Index = (uint)i });
        return cache;
    }

    private static C.NumberingCache NumCache(IReadOnlyList<double?> values)
    {
        var cache = new C.NumberingCache(new C.FormatCode("General"), new C.PointCount { Val = (uint)values.Count });
        for (var i = 0; i < values.Count; i++)
            if (values[i] is double d) cache.Append(new C.NumericPoint(new C.NumericValue(d.ToString("R", CultureInfo.InvariantCulture))) { Index = (uint)i });
        return cache;
    }

    /// <summary>Lee un gráfico (de NovaCalc o uno sencillo de Excel): tipo, título y rango de datos.</summary>
    public static ChartModel? Read(ChartPart part, Workbook wb)
    {
        var space = part.ChartSpace;
        var plot = space?.Descendants<C.PlotArea>().FirstOrDefault();
        if (plot is null) return null;
        ChartKind? kind = null;
        foreach (var e in plot.ChildElements)
        {
            kind = e switch
            {
                C.BarChart b => b.GetFirstChild<C.BarDirection>()?.Val?.Value == C.BarDirectionValues.Bar ? ChartKind.Bar : ChartKind.Column,
                C.Bar3DChart => ChartKind.Column,
                C.LineChart or C.Line3DChart => ChartKind.Line,
                C.AreaChart or C.Area3DChart => ChartKind.Area,
                C.PieChart or C.Pie3DChart or C.DoughnutChart => ChartKind.Pie,
                C.ScatterChart => ChartKind.Scatter,
                _ => kind,
            };
            if (kind is not null) break;
        }
        if (kind is null) return null;

        RangeRef? union = null;
        foreach (var f in plot.Descendants<C.Formula>())
        {
            try
            {
                var node = FormulaParser.Parse(f.Text);
                RangeRef? r = node switch { RangeNode g => g.Range, RefNode n => RangeRef.Single(n.Cell), _ => null };
                if (r is not null) union = union is null ? r : union.Value.Union(r.Value);
            }
            catch (FormulaException)
            {
                // Fórmulas no reconocidas (nombres definidos): se ignoran.
            }
        }
        if (union is null) return null;

        var title = string.Concat(space!.Descendants<C.Title>().FirstOrDefault()?.Descendants<A.Text>().Select(t => t.Text) ?? Array.Empty<string>());
        return new ChartModel
        {
            Kind = kind.Value,
            Data = union.Value,
            Title = title,
            ShowLegend = space.Descendants<C.Legend>().Any(),
        };
    }
}
