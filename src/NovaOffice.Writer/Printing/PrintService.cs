using System.Globalization;
using System.IO.Packaging;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Xps;
using System.Windows.Xps.Packaging;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Printing;

/// <summary>
/// Paginación para impresión y vista previa. Se trabaja sobre una copia del documento
/// (ida y vuelta por .docx), así lo impreso es exactamente lo que se guarda.
/// </summary>
public static class PrintService
{
    /// <summary>Copia lista para paginar: tamaño de página, márgenes, columnas y notas al final.</summary>
    public static (FlowDocument Document, WriterDocumentModel Model) CreatePrintDocument(WriterDocumentModel source, bool includeFootnotes = true)
    {
        var model = DocxReader.Read(DocxWriter.ToBytes(source));
        var doc = model.Document;
        var ps = model.PageSetup;
        doc.PageWidth = ps.Width;
        doc.PageHeight = ps.Height;
        doc.PagePadding = new Thickness(ps.MarginLeft, ps.MarginTop, ps.MarginRight, ps.MarginBottom);
        doc.ColumnGap = ps.Columns > 1 ? ps.ColumnGap : 0;
        doc.ColumnWidth = ps.Columns > 1 ? (ps.ContentWidth - ps.ColumnGap * (ps.Columns - 1)) / ps.Columns : ps.ContentWidth + 1000;
        doc.ColumnRuleWidth = 0;
        doc.IsColumnWidthFlexible = false;

        // Ocultar las marcas del control de cambios en la copia impresa: se imprime el resultado final.
        foreach (var run in WriterDocumentModel.AllInlines(doc.Blocks).OfType<Run>().Where(r => r.Tag is TrackedChange).ToList())
        {
            if (((TrackedChange)run.Tag).Kind == TrackedChangeKind.Delete) run.Text = "";
            else
            {
                run.ClearValue(TextElement.ForegroundProperty);
                run.ClearValue(Inline.TextDecorationsProperty);
            }
        }

        // El fondo de los campos de correspondencia sólo es una ayuda en pantalla.
        foreach (var run in WriterDocumentModel.AllInlines(doc.Blocks).OfType<Run>().Where(r => r.Tag is MergeField)) run.Background = null;

        if (includeFootnotes && model.Footnotes.Count > 0)
        {
            // WPF no reparte notas por página: se agrupan al final, separadas por una línea.
            var separator = new Paragraph { BorderBrush = Brushes.Gray, BorderThickness = new Thickness(0, 0.75, 0, 0), Margin = new Thickness(0, 18, ps.ContentWidth * 0.6, 4), FontSize = 2 };
            doc.Blocks.Add(separator);
            foreach (var f in model.Footnotes.OrderBy(f => f.IsEndnote).ThenBy(f => f.Number))
            {
                var p = new Paragraph { FontSize = Units.PtToDip(9), Margin = new Thickness(0, 0, 0, 2) };
                p.Inlines.Add(new Run(f.Label) { BaselineAlignment = BaselineAlignment.Superscript, FontSize = Units.PtToDip(7) });
                p.Inlines.Add(new Run(" " + f.Text));
                doc.Blocks.Add(p);
            }
        }
        return (doc, model);
    }

    public static DocumentPaginator CreatePaginator(WriterDocumentModel source, out int pageCount)
    {
        var (doc, model) = CreatePrintDocument(source);
        var inner = ((IDocumentPaginatorSource)doc).DocumentPaginator;
        inner.PageSize = new Size(model.PageSetup.Width, model.PageSetup.Height);
        inner.ComputePageCount();
        pageCount = inner.PageCount;
        return new HeaderFooterPaginator(inner, model.HeaderFooter, model.PageSetup);
    }

    /// <summary>Página en la que empieza cada título (para la tabla de contenido).</summary>
    public static IReadOnlyList<int> ComputeHeadingPages(WriterDocumentModel source)
    {
        var (doc, model) = CreatePrintDocument(source, includeFootnotes: false);
        var paginator = (DynamicDocumentPaginator)((IDocumentPaginatorSource)doc).DocumentPaginator;
        paginator.PageSize = new Size(model.PageSetup.Width, model.PageSetup.Height);
        paginator.ComputePageCount();
        return model.Headings().Select(h => paginator.GetPageNumber(h.ContentStart) + 1).ToList();
    }

    public static int CountPages(WriterDocumentModel source)
    {
        CreatePaginator(source, out var count);
        return count;
    }

    /// <summary>Muestra el diálogo de impresión de Windows e imprime. Devuelve false si se canceló.</summary>
    public static bool Print(WriterDocumentModel model, string title, Window? owner)
    {
        var paginator = CreatePaginator(model, out var pages);
        var dialog = new PrintDialog { UserPageRangeEnabled = true, MinPage = 1, MaxPage = (uint)Math.Max(1, pages), PageRange = new PageRange(1, Math.Max(1, pages)) };
        if (dialog.PrintTicket is { } ticket)
        {
            ticket.PageOrientation = model.PageSetup.Orientation == Model.PageOrientation.Landscape
                ? System.Printing.PageOrientation.Landscape : System.Printing.PageOrientation.Portrait;
            ticket.PageMediaSize = model.PageSetup.Paper switch
            {
                PaperKind.A4 => new PageMediaSize(PageMediaSizeName.ISOA4),
                PaperKind.Legal => new PageMediaSize(PageMediaSizeName.NorthAmericaLegal),
                _ => new PageMediaSize(PageMediaSizeName.NorthAmericaLetter),
            };
        }
        if (dialog.ShowDialog() != true) return false;

        DocumentPaginator toPrint = paginator;
        if (dialog.PageRangeSelection == PageRangeSelection.UserPages)
            toPrint = new PageRangePaginator(paginator, dialog.PageRange.PageFrom, dialog.PageRange.PageTo);
        dialog.PrintDocument(toPrint, title);
        return true;
    }

    /// <summary>Genera un documento XPS en memoria para la vista previa.</summary>
    public static (FixedDocumentSequence Sequence, IDisposable Lifetime) CreatePreview(WriterDocumentModel model)
    {
        var paginator = CreatePaginator(model, out _);
        var stream = new MemoryStream();
        var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite);
        var uri = new Uri($"pack://novaoffice-preview-{Guid.NewGuid():N}.xps");
        PackageStore.AddPackage(uri, package);
        var xps = new XpsDocument(package, CompressionOption.Fast, uri.AbsoluteUri);
        XpsDocument.CreateXpsDocumentWriter(xps).Write(paginator);
        var sequence = xps.GetFixedDocumentSequence();
        return (sequence, new PreviewLifetime(uri, package, xps, stream));
    }

    private sealed class PreviewLifetime(Uri uri, Package package, XpsDocument xps, Stream stream) : IDisposable
    {
        public void Dispose()
        {
            PackageStore.RemovePackage(uri);
            xps.Close();
            package.Close();
            stream.Dispose();
        }
    }
}

/// <summary>Añade encabezado y pie (con número de página) a cada página.</summary>
public sealed class HeaderFooterPaginator : DocumentPaginator
{
    private readonly DocumentPaginator _inner;
    private readonly HeaderFooter _hf;
    private readonly PageSetup _ps;

    public HeaderFooterPaginator(DocumentPaginator inner, HeaderFooter hf, PageSetup ps)
    {
        _inner = inner;
        _hf = hf;
        _ps = ps;
    }

    public override bool IsPageCountValid => _inner.IsPageCountValid;
    public override int PageCount => _inner.PageCount;
    public override Size PageSize { get => _inner.PageSize; set => _inner.PageSize = value; }
    public override IDocumentPaginatorSource Source => _inner.Source;

    public override DocumentPage GetPage(int pageNumber)
    {
        var page = _inner.GetPage(pageNumber);
        var container = new ContainerVisual();
        container.Children.Add(new ContainerVisual { Children = { page.Visual } });

        var number = pageNumber + 1;
        var total = _inner.PageCount;
        var header = new DrawingVisual();
        using (var dc = header.RenderOpen())
        {
            var typeface = new Typeface("Calibri");
            var headerText = HeaderFooter.Resolve(_hf.HeaderText, number, total);
            if (headerText.Length > 0) DrawText(dc, headerText, typeface, _ps.MarginLeft, _ps.MarginTop / 2 - 8, TextAlignment.Left);
            if (_hf.PageNumbers == PageNumberPosition.HeaderRight)
                DrawText(dc, number.ToString(CultureInfo.InvariantCulture), typeface, _ps.MarginLeft, _ps.MarginTop / 2 - 8, TextAlignment.Right);

            var footerY = _ps.Height - _ps.MarginBottom / 2 - 8;
            var footerText = HeaderFooter.Resolve(_hf.FooterText, number, total);
            if (footerText.Length > 0) DrawText(dc, footerText, typeface, _ps.MarginLeft, footerY, TextAlignment.Left);
            if (_hf.PageNumbers is PageNumberPosition.FooterCenter or PageNumberPosition.FooterRight)
                DrawText(dc, number.ToString(CultureInfo.InvariantCulture), typeface, _ps.MarginLeft, footerY,
                    _hf.PageNumbers == PageNumberPosition.FooterCenter ? TextAlignment.Center : TextAlignment.Right);
        }
        container.Children.Add(header);
        return new DocumentPage(container, page.Size, page.BleedBox, page.ContentBox);
    }

    private void DrawText(DrawingContext dc, string text, Typeface typeface, double x, double y, TextAlignment alignment)
    {
        var lines = text.Replace("\r", "").Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            var ft = new FormattedText(lines[i], CultureInfo.CurrentCulture, FlowDirection.LeftToRight, typeface, Units.PtToDip(9),
                Brushes.DimGray, 1.0) { MaxTextWidth = _ps.ContentWidth, TextAlignment = alignment };
            dc.DrawText(ft, new Point(x, y + i * 14 - (lines.Length - 1) * 7));
        }
    }
}

/// <summary>Imprime sólo un intervalo de páginas.</summary>
public sealed class PageRangePaginator : DocumentPaginator
{
    private readonly DocumentPaginator _inner;
    private readonly int _from;
    private readonly int _count;

    public PageRangePaginator(DocumentPaginator inner, int from, int to)
    {
        _inner = inner;
        _from = Math.Max(0, from - 1);
        _count = Math.Max(0, Math.Min(to, inner.PageCount) - _from);
    }

    public override bool IsPageCountValid => true;
    public override int PageCount => _count;
    public override Size PageSize { get => _inner.PageSize; set => _inner.PageSize = value; }
    public override IDocumentPaginatorSource Source => _inner.Source;
    public override DocumentPage GetPage(int pageNumber) => _inner.GetPage(pageNumber + _from);
}
