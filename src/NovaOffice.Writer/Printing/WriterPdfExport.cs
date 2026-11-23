using System.Windows;
using System.Windows.Documents;
using NovaOffice.Core.Modules;
using NovaOffice.Pdf.Engine.Writing;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Printing;

/// <summary>
/// "Guardar como PDF" de NovaWriter: las mismas páginas que se imprimen (encabezados, pies,
/// columnas, notas), con texto real, marcadores desde los títulos, hipervínculos y comentarios.
/// </summary>
public static class WriterPdfExport
{
    public static byte[] Export(WriterDocumentModel source, PdfExportOptions options, string title)
    {
        var (doc, model) = PrintService.CreatePrintDocument(source);
        var inner = (DynamicDocumentPaginator)((IDocumentPaginatorSource)doc).DocumentPaginator;
        inner.PageSize = new Size(model.PageSetup.Width, model.PageSetup.Height);
        inner.ComputePageCount();
        var paginator = new HeaderFooterPaginator(inner, model.HeaderFooter, model.PageSetup);

        var builder = PdfExportBridge.CreateBuilder(options, title);
        var pages = PdfExportBridge.PagesInRange(options, inner.PageCount);
        var map = new Dictionary<int, int>();
        foreach (var p in pages)
        {
            map[p] = builder.PageCount;
            builder.AddPage(paginator.GetPage(p));
        }

        int? Target(TextPointer at)
        {
            var page = inner.GetPageNumber(at);
            return map.TryGetValue(page, out var index) ? index : null;
        }

        if (options.Bookmarks)
        {
            var cursor = new Dictionary<int, int>();
            foreach (var heading in model.Headings())
            {
                var text = WriterDocumentModel.PlainText(heading).Trim();
                if (text.Length == 0 || Target(heading.ContentStart) is not { } page) continue;
                var found = builder.FindText(page, text, cursor.GetValueOrDefault(page));
                var level = model.Styles.Get(WriterProps.GetStyleId(heading)).OutlineLevel;
                builder.AddBookmark(text, level, page, found?.Rects[0].Top ?? 0);
                if (found is { } f) cursor[page] = f.End;
            }
        }

        if (options.Hyperlinks)
        {
            var cursor = new Dictionary<int, int>();
            foreach (var link in WriterDocumentModel.AllInlines(doc.Blocks).OfType<Hyperlink>())
            {
                if (link.NavigateUri is not { IsAbsoluteUri: true } uri || Target(link.ContentStart) is not { } page) continue;
                var text = new TextRange(link.ContentStart, link.ContentEnd).Text.Trim();
                if (text.Length == 0) continue;
                if (builder.FindText(page, text, cursor.GetValueOrDefault(page)) is not { } found) continue;
                foreach (var rect in found.Rects) builder.AddUriLink(page, rect, uri.AbsoluteUri);
                cursor[page] = found.End;
            }
        }

        if (options.Comments)
        {
            foreach (var comment in model.Comments)
            {
                if (Target(comment.Start) is not { } page) continue;
                var anchor = new TextRange(comment.Start, comment.End).Text.Trim();
                var found = anchor.Length > 0 ? builder.FindText(page, anchor) : null;
                var at = found is { } f ? new Point(f.Rects[0].Right + 2, f.Rects[0].Top) : new Point(model.PageSetup.Width - 40, 40);
                builder.AddNote(page, at, comment.Author, comment.Text);
            }
        }
        return builder.ToBytes();
    }
}
