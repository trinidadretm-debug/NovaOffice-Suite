using System.Globalization;
using System.IO.Packaging;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Xps;
using System.Windows.Xps.Packaging;
using NovaOffice.Calc.Engine;

namespace NovaOffice.Calc.Views;

/// <summary>Opciones de impresión (también las usará la exportación a PDF).</summary>
public sealed record CalcPrintOptions(bool Landscape = false, bool FitToWidth = true, bool GridLines = true, bool Headers = false, RangeRef? Area = null, bool FitToPage = false);

/// <summary>Pagina una hoja: celdas con formato, ajuste al ancho de página y encabezado con el nombre de la hoja.</summary>
public sealed class SheetPaginator : DocumentPaginator
{
    private readonly Worksheet _sheet;
    private readonly CalcPrintOptions _options;
    private readonly RangeRef _area;
    private readonly List<(int RowStart, int RowEnd, int ColStart, int ColEnd)> _pages = new();
    private readonly double _scale;
    private readonly string _title;
    private const double Margin = 48;

    private readonly Workbook? _workbook;

    public SheetPaginator(Worksheet sheet, CalcPrintOptions options, string title, Workbook? workbook = null)
    {
        _workbook = workbook;
        _sheet = sheet;
        _options = options;
        _title = title;
        _area = options.Area ?? sheet.PrintArea ?? sheet.UsedRange ?? RangeRef.Single(new CellRef(0, 0));
        var letter = new Size(8.5 * 96, 11 * 96);
        PageSize = options.Landscape ? new Size(letter.Height, letter.Width) : letter;

        var contentWidth = PageSize.Width - 2 * Margin;
        var contentHeight = PageSize.Height - 2 * Margin - 24;
        var totalWidth = Enumerable.Range(_area.Col1, _area.Cols).Sum(sheet.ColumnWidth);
        _scale = options.FitToWidth && totalWidth > contentWidth ? contentWidth / totalWidth : 1;
        if (options.FitToPage)
        {
            // Ajustar a una página: se reduce lo necesario para que todo el área quepa a lo ancho y a lo alto.
            var totalHeight = Enumerable.Range(_area.Row1, _area.Rows).Sum(sheet.RowHeight);
            _scale = Math.Min(1, Math.Min(contentWidth / Math.Max(1, totalWidth), contentHeight / Math.Max(1, totalHeight)));
        }

        // Cortes de página: columnas que caben a lo ancho y filas a lo alto.
        var colBreaks = new List<(int, int)>();
        var start = _area.Col1;
        double width = 0;
        for (var c = _area.Col1; c <= _area.Col2; c++)
        {
            var w = sheet.ColumnWidth(c) * _scale;
            if (width + w > contentWidth && c > start) { colBreaks.Add((start, c - 1)); start = c; width = 0; }
            width += w;
        }
        colBreaks.Add((start, _area.Col2));

        var rowBreaks = new List<(int, int)>();
        start = _area.Row1;
        double height = 0;
        for (var r = _area.Row1; r <= _area.Row2; r++)
        {
            var h = sheet.RowHeight(r) * _scale;
            if (height + h > contentHeight && r > start) { rowBreaks.Add((start, r - 1)); start = r; height = 0; }
            height += h;
        }
        rowBreaks.Add((start, _area.Row2));

        foreach (var (r1, r2) in rowBreaks)
        foreach (var (c1, c2) in colBreaks)
            _pages.Add((r1, r2, c1, c2));
    }

    private readonly Dictionary<(string, bool, bool), Typeface> _typefaces = new();

    private Typeface TypefaceFor(string family, bool italic, bool bold)
    {
        if (!_typefaces.TryGetValue((family, italic, bold), out var typeface))
            _typefaces[(family, italic, bold)] = typeface = new Typeface(new FontFamily(family), italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
        return typeface;
    }

    public double Scale => _scale;
    public const double PageMargin = Margin;

    /// <summary>Filas y columnas que ocupa la página (para colocar los gráficos al exportar).</summary>
    public (int RowStart, int RowEnd, int ColStart, int ColEnd) Region(int page) => _pages[page];

    public override bool IsPageCountValid => true;
    public override int PageCount => _pages.Count;
    public override Size PageSize { get; set; }
    public override IDocumentPaginatorSource? Source => null;

    public override DocumentPage GetPage(int pageNumber)
    {
        var (r1, r2, c1, c2) = _pages[pageNumber];
        // Se graba en un DrawingGroup (y no directamente en el DrawingVisual): así la exportación a PDF
        // lee el dibujo al instante en lugar de que WPF tenga que reconstruirlo celda a celda.
        var drawing = new DrawingGroup();
        using (var dc = drawing.Open())
        {
            var ppd = 1.0;
            var header = new FormattedText($"{_title} — {_sheet.Name}", CultureInfo.CurrentCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), 10, Brushes.DimGray, ppd);
            dc.DrawText(header, new Point(Margin, Margin - 20));
            var footer = new FormattedText($"Página {pageNumber + 1} de {PageCount}", CultureInfo.CurrentCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), 10, Brushes.DimGray, ppd);
            dc.DrawText(footer, new Point(PageSize.Width - Margin - footer.Width, PageSize.Height - Margin + 8));

            var gridPen = new Pen(new SolidColorBrush(Color.FromRgb(0xD0, 0xD0, 0xD0)), 0.5);
            var y = Margin + 4;
            for (var r = r1; r <= r2; r++)
            {
                var h = _sheet.RowHeight(r) * _scale;
                if (h <= 0) continue;
                var x = Margin;
                for (var c = c1; c <= c2; c++)
                {
                    var w = _sheet.ColumnWidth(c) * _scale;
                    var rect = new Rect(x, y, w, h);
                    var at = new CellRef(r, c);
                    var cell = _sheet.Get(at);
                    var conditional = SheetOps.ConditionalStyle(_sheet, at);
                    var fill = conditional?.Fill ?? cell?.Style.Fill;
                    if (fill is not null) dc.DrawRectangle(SheetGrid.BrushFor(fill), null, rect);
                    if (_options.GridLines) dc.DrawRectangle(null, gridPen, rect);
                    foreach (var spark in _sheet.Sparklines)
                        if (spark.Cell == at) SheetGrid.DrawSparkline(dc, _workbook, _sheet, spark, rect);
                    if (cell is not null)
                    {
                        var style = cell.Style;
                        if (style.Borders != Borders.None)
                        {
                            var pen = new Pen(SheetGrid.BrushFor(style.BorderColor), 0.75);
                            if (style.Borders.HasFlag(Borders.Top)) dc.DrawLine(pen, rect.TopLeft, rect.TopRight);
                            if (style.Borders.HasFlag(Borders.Bottom)) dc.DrawLine(pen, rect.BottomLeft, rect.BottomRight);
                            if (style.Borders.HasFlag(Borders.Left)) dc.DrawLine(pen, rect.TopLeft, rect.BottomLeft);
                            if (style.Borders.HasFlag(Borders.Right)) dc.DrawLine(pen, rect.TopRight, rect.BottomRight);
                        }
                        var formatted = NumberFormatter.Format(cell.Value, style.NumberFormat);
                        if (formatted.Text.Length > 0)
                        {
                            var ft = new FormattedText(formatted.Text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                                TypefaceFor(style.FontFamily, style.Italic, style.Bold),
                                Math.Max(4, style.FontSize * 96 / 72 * _scale), SheetGrid.BrushFor(conditional?.FontColor ?? formatted.Color ?? style.FontColor), ppd);
                            var right = style.HAlign == HAlign.Right || (style.HAlign == HAlign.General && formatted.AlignRight);
                            var tx = style.HAlign == HAlign.Center ? rect.Left + (w - ft.Width) / 2 : right ? rect.Right - ft.Width - 2 : rect.Left + 2;
                            var mergeWidth = _sheet.MergeAt(at) is { } m && m.TopLeft == at ? Enumerable.Range(m.Col1, m.Cols).Sum(_sheet.ColumnWidth) * _scale : w;
                            dc.PushClip(new RectangleGeometry(new Rect(rect.Left, rect.Top, cell.Value is string ? Math.Max(mergeWidth, Math.Min(ft.Width + 4, PageSize.Width - Margin - rect.Left)) : mergeWidth, h)));
                            dc.DrawText(ft, new Point(tx, rect.Bottom - ft.Height - 1));
                            dc.Pop();
                        }
                    }
                    x += w;
                }
                y += h;
            }

            // Imágenes cuya esquina cae dentro de la página.
            double pageLeft = Enumerable.Range(0, c1).Sum(_sheet.ColumnWidth), pageTop = Enumerable.Range(0, r1).Sum(_sheet.RowHeight);
            double pageWidth = Enumerable.Range(c1, c2 - c1 + 1).Sum(_sheet.ColumnWidth), pageHeight = Enumerable.Range(r1, r2 - r1 + 1).Sum(_sheet.RowHeight);
            foreach (var picture in _sheet.Pictures)
            {
                var at = new Rect(picture.Left - pageLeft, picture.Top - pageTop, picture.Width, picture.Height);
                if (at.X < 0 || at.Y < 0 || at.X >= pageWidth || at.Y >= pageHeight || SheetGrid.LoadImage(picture.Bytes) is not { } image) continue;
                at.Scale(_scale, _scale);
                at.Offset(Margin, Margin + 4);
                dc.DrawImage(image, at);
            }
        }
        drawing.Freeze();
        var visual = new DrawingVisual();
        using (var vdc = visual.RenderOpen()) vdc.DrawDrawing(drawing);
        return new DocumentPage(visual, PageSize, new Rect(PageSize), new Rect(PageSize));
    }
}

public static class CalcPrint
{
    public static CalcPrintOptions? AskOptions(Window? owner, bool hasSelection)
    {
        var b = new UI.Dialogs.DialogBuilder(owner, "Imprimir hoja", 420);
        var what = b.Row("Imprimir:", UI.Dialogs.DialogBuilder.Combo(new[] { (false, "Hoja completa (o su área de impresión)"), (true, "Sólo la selección") }, false));
        what.IsEnabled = hasSelection;
        var orientation = b.Row("Orientación:", UI.Dialogs.DialogBuilder.Combo(new[] { (false, "Vertical"), (true, "Horizontal") }, false));
        var fit = b.Row("Ajustar al ancho de la página:", new CheckBox { IsChecked = true });
        var grid = b.Row("Imprimir líneas de cuadrícula:", new CheckBox { IsChecked = true });
        if (!b.Show(okText: "Continuar")) return null;
        return new CalcPrintOptions((bool)orientation.SelectedValue, fit.IsChecked == true, grid.IsChecked == true, false, (bool)what.SelectedValue ? RangeRef.Single(new CellRef(0, 0)) : null);
    }

    public static void Print(Workbook wb, Worksheet sheet, RangeRef selection, Window? owner, string title)
    {
        if (AskOptions(owner, !selection.IsSingleCell) is not { } options) return;
        if (options.Area is not null) options = options with { Area = selection };
        var paginator = new SheetPaginator(sheet, options, title, wb);
        var dialog = new PrintDialog { UserPageRangeEnabled = false };
        if (dialog.PrintTicket is { } ticket)
            ticket.PageOrientation = options.Landscape ? PageOrientation.Landscape : PageOrientation.Portrait;
        if (dialog.ShowDialog() == true) dialog.PrintDocument(paginator, $"{title} — {sheet.Name}");
    }

    public static void Preview(Workbook wb, Worksheet sheet, Window? owner, string title)
    {
        var paginator = new SheetPaginator(sheet, new CalcPrintOptions(), title, wb);
        var stream = new MemoryStream();
        var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite);
        var uri = new Uri($"pack://novacalc-preview-{Guid.NewGuid():N}.xps");
        PackageStore.AddPackage(uri, package);
        var xps = new XpsDocument(package, CompressionOption.Fast, uri.AbsoluteUri);
        XpsDocument.CreateXpsDocumentWriter(xps).Write(paginator);
        var window = new Window
        {
            Title = $"Vista previa — {sheet.Name}",
            Width = 1000,
            Height = 760,
            Owner = owner,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = new DocumentViewer { Document = xps.GetFixedDocumentSequence() },
        };
        window.Closed += (_, _) =>
        {
            PackageStore.RemovePackage(uri);
            xps.Close();
            package.Close();
            stream.Dispose();
        };
        window.Show();
    }
}
