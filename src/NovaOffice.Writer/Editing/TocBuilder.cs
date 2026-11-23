using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Tabla de contenido automática a partir de los párrafos con estilo Título 1/2/3.
/// Los números de página se calculan paginando el documento con la configuración de impresión.
/// </summary>
public static class TocBuilder
{
    public const string Title = "Contenido";

    public static IReadOnlyList<TocEntry> BuildEntries(WriterDocumentModel model, IReadOnlyList<int>? pages)
    {
        var headings = model.Headings().ToList();
        return headings.Select((p, i) => new TocEntry(
                WriterDocumentModel.PlainText(p).Trim(),
                model.Styles.Get(WriterProps.GetStyleId(p)).OutlineLevel,
                pages is not null && i < pages.Count ? pages[i] : null,
                p))
            .Where(e => e.Text.Length > 0)
            .ToList();
    }

    public static Section CreateSection(WriterDocumentModel model, IReadOnlyList<TocEntry> entries)
    {
        var section = new Section { Margin = new Thickness(0, 0, 0, 12) };
        WriterProps.SetIsToc(section, true);
        Fill(section, model, entries);
        return section;
    }

    public static void Fill(Section section, WriterDocumentModel model, IReadOnlyList<TocEntry> entries)
    {
        section.Blocks.Clear();
        var heading = model.NewParagraph(StyleSet.Heading1Id, Title);
        section.Blocks.Add(heading);

        if (entries.Count == 0)
        {
            section.Blocks.Add(model.NewParagraph(StyleSet.NormalId,
                "No hay títulos. Aplique los estilos Título 1, 2 o 3 y actualice la tabla."));
            return;
        }

        var table = new Table { CellSpacing = 0 };
        table.Columns.Add(new TableColumn { Width = new GridLength(1, GridUnitType.Star) });
        table.Columns.Add(new TableColumn { Width = new GridLength(56) });
        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        foreach (var entry in entries)
        {
            var row = new TableRow { Tag = entry };
            var text = new Paragraph(new Run(entry.Text))
            {
                Margin = new Thickness((entry.Level - 1) * 18, 1, 0, 1),
                FontWeight = entry.Level == 1 ? FontWeights.SemiBold : FontWeights.Normal,
                Cursor = System.Windows.Input.Cursors.Hand,
                ToolTip = "Ctrl+clic para ir al título",
            };
            var page = new Paragraph(new Run(entry.Page?.ToString() ?? "")) { TextAlignment = TextAlignment.Right, Margin = new Thickness(0, 1, 0, 1), Foreground = Brushes.DimGray };
            row.Cells.Add(new TableCell(text));
            row.Cells.Add(new TableCell(page));
            group.Rows.Add(row);
        }
        section.Blocks.Add(table);
    }

    public static Section? FindToc(WriterDocumentModel model) =>
        model.Document.Blocks.OfType<Section>().FirstOrDefault(WriterProps.GetIsToc);

    /// <summary>Entrada de la tabla en la posición dada (para Ctrl+clic).</summary>
    public static TocEntry? EntryAt(TextPointer pointer)
    {
        for (DependencyObject? e = pointer.Parent; e is not null; e = LogicalTreeHelper.GetParent(e))
            if (e is TableRow { Tag: TocEntry entry }) return entry;
        return null;
    }
}
