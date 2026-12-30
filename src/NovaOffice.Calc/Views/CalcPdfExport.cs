using System.Windows;
using System.Windows.Media;
using NovaOffice.Calc.Engine;
using NovaOffice.Core.Modules;
using NovaOffice.Pdf.Engine.Writing;

namespace NovaOffice.Calc.Views;

/// <summary>
/// "Guardar como PDF" de NovaCalc: hoja actual, todas las hojas o la selección, con ajuste a una
/// página, gráficos vectoriales y un marcador por hoja.
/// </summary>
public static class CalcPdfExport
{
    public static byte[] Export(Workbook workbook, Worksheet active, RangeRef? selection, PdfExportOptions options, string title)
    {
        var sheets = options.CalcScope == "workbook" ? workbook.Sheets.ToList() : new List<Worksheet> { active };
        var area = options.CalcScope == "selection" && selection is { IsSingleCell: false } s ? s : (RangeRef?)null;
        var builder = PdfExportBridge.CreateBuilder(options, title);
        var pageNumber = 0;
        foreach (var sheet in sheets)
        {
            if (area is null && sheet.UsedRange is null && sheet.Charts.Count == 0 && sheets.Count > 1) continue;
            var paginator = new SheetPaginator(sheet, new CalcPrintOptions(options.CalcLandscape, true, true, false, area, options.CalcFitToPage), Path.GetFileNameWithoutExtension(title), workbook);
            var first = true;
            for (var p = 0; p < paginator.PageCount; p++)
            {
                pageNumber++;
                if (!options.InRange(pageNumber)) continue;
                var page = paginator.GetPage(p);
                var container = new ContainerVisual();
                container.Children.Add(page.Visual);
                AddCharts(container, sheet, paginator, p);
                builder.AddPage(container, page.Size);
                if (first && options.Bookmarks) builder.AddBookmark(sheet.Name, 1, builder.PageCount - 1, 0);
                first = false;
            }
        }
        return builder.ToBytes();
    }

    /// <summary>Los gráficos cuya esquina cae dentro de la página se dibujan con el mismo control que en pantalla.</summary>
    private static void AddCharts(ContainerVisual container, Worksheet sheet, SheetPaginator paginator, int page)
    {
        if (sheet.Charts.Count == 0) return;
        var (r1, r2, c1, c2) = paginator.Region(page);
        double X(int col) => Enumerable.Range(0, Math.Max(0, col)).Sum(sheet.ColumnWidth);
        double Y(int row) => Enumerable.Range(0, Math.Max(0, row)).Sum(sheet.RowHeight);
        var left = X(c1);
        var right = X(c2 + 1);
        var top = Y(r1);
        var bottom = Y(r2 + 1);
        foreach (var chart in sheet.Charts)
        {
            if (chart.Left < left || chart.Left >= right || chart.Top < top || chart.Top >= bottom) continue;
            var scale = paginator.Scale;
            var view = new ChartView { Model = chart, Sheet = sheet, Width = chart.Width, Height = chart.Height };
            var host = new System.Windows.Controls.Border
            {
                Child = view,
                LayoutTransform = new ScaleTransform(scale, scale),
            };
            host.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            host.Arrange(new Rect(new Point(SheetPaginator.PageMargin + (chart.Left - left) * scale, SheetPaginator.PageMargin + 4 + (chart.Top - top) * scale), host.DesiredSize));
            host.UpdateLayout();
            container.Children.Add(host);
        }
    }
}
