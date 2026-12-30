using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace NovaOffice.Writer.Model;

/// <summary>
/// Documento de NovaWriter: el FlowDocument editable más todo lo que Word guarda aparte
/// (configuración de página, encabezado/pie, estilos, comentarios y notas al pie).
/// </summary>
public sealed class WriterDocumentModel
{
    public WriterDocumentModel(StyleSet? styles = null)
    {
        Styles = styles ?? StyleSet.CreateDefault();
        Document = new FlowDocument();
        ApplyDocumentDefaults();
    }

    public FlowDocument Document { get; private set; }
    public PageSetup PageSetup { get; set; } = new();
    public HeaderFooter HeaderFooter { get; set; } = new();
    public StyleSet Styles { get; set; }
    public ObservableCollection<DocComment> Comments { get; } = new();
    public ObservableCollection<Footnote> Footnotes { get; } = new();
    /// <summary>Fuentes bibliográficas del documento.</summary>
    public List<BibliographySource> Sources { get; } = new();
    public bool TrackChanges { get; set; }
    public string Title { get; set; } = "";
    public string Author { get; set; } = "";

    public static WriterDocumentModel CreateBlank()
    {
        var model = new WriterDocumentModel();
        model.Document.Blocks.Add(model.NewParagraph(StyleSet.NormalId));
        return model;
    }

    public void ApplyDocumentDefaults()
    {
        var normal = Styles.Normal;
        Document.FontFamily = new FontFamily(normal.FontFamily);
        Document.FontSize = Units.PtToDip(normal.FontSizePt);
        Document.Foreground = Brushes.Black;
        Document.Background = Brushes.White;
        Document.TextAlignment = TextAlignment.Left;
        Document.PagePadding = new Thickness(0);
        Document.IsOptimalParagraphEnabled = false;
        Document.IsHyphenationEnabled = false;
    }

    /// <summary>
    /// Las tablas a todo el ancho de Word y LibreOffice sobresalen un par de píxeles por sus bordes y WPF recortaría
    /// el derecho. Las que son claramente más anchas que la página se dejan como están.
    /// </summary>
    public void FitTables()
    {
        var room = PageSetup.ContentWidth - 2;
        foreach (var table in Document.Blocks.OfType<Table>())
        {
            var total = table.Columns.Sum(c => c.Width.IsAbsolute ? c.Width.Value : double.NaN);
            if (!(total > room && total < room * 1.04)) continue;
            foreach (var column in table.Columns) column.Width = new GridLength(column.Width.Value * room / total);
        }
    }

    public Paragraph NewParagraph(string styleId, string text = "")
    {
        var p = new Paragraph();
        if (text.Length > 0) p.Inlines.Add(new Run(text));
        Styles.Apply(p, styleId, clearDirect: false);
        return p;
    }

    /// <summary>Vuelve a aplicar todos los estilos (tras editar una definición de estilo).</summary>
    public void ReapplyStyles()
    {
        ApplyDocumentDefaults();
        foreach (var p in AllParagraphs(Document.Blocks))
        {
            var spacing = WriterProps.GetLineSpacing(p);
            var align = p.ReadLocalValue(Block.TextAlignmentProperty);
            Styles.Apply(p, WriterProps.GetStyleId(p), clearDirect: false);
            if (!double.IsNaN(spacing)) StyleSet.ApplyLineSpacing(p, spacing);
            if (align is TextAlignment a) p.TextAlignment = a;
        }
    }

    public int NextCommentId() => Comments.Count == 0 ? 1 : Comments.Max(c => c.Id) + 1;
    public int NextFootnoteId() => Footnotes.Count == 0 ? 1 : Footnotes.Max(f => f.Id) + 1;

    /// <summary>Renumera las notas al pie según su orden y elimina las que perdieron su marca.</summary>
    public void RenumberFootnotes()
    {
        var order = AllInlines(Document.Blocks).OfType<Run>()
            .Where(r => r.Tag is FootnoteReference).ToList();
        int feet = 0, ends = 0;
        foreach (var run in order)
        {
            var footnote = Footnotes.FirstOrDefault(f => f.Id == ((FootnoteReference)run.Tag).Id);
            if (footnote is null) continue;
            var previous = footnote.Label;
            footnote.Marker = run;
            footnote.Number = footnote.IsEndnote ? ++ends : ++feet;
            if (run.Text == footnote.Label) continue;
            // Texto que se escribió pegado a la marca: se saca de ella en vez de perderlo.
            if (run.Text.Length > previous.Length && run.Text.StartsWith(previous, StringComparison.Ordinal))
            {
                var rest = new Run(run.Text[previous.Length..]);
                if (run.Parent is Span span) span.Inlines.InsertAfter(run, rest);
                else if (run.Parent is Paragraph paragraph) paragraph.Inlines.InsertAfter(run, rest);
            }
            run.Text = footnote.Label;
        }

        foreach (var orphan in Footnotes.Where(f => !order.Contains(f.Marker)).ToList())
            Footnotes.Remove(orphan);

        var sorted = Footnotes.OrderBy(f => f.IsEndnote).ThenBy(f => f.Number).ToList();
        for (var i = 0; i < sorted.Count; i++)
        {
            var current = Footnotes.IndexOf(sorted[i]);
            if (current != i) Footnotes.Move(current, i);
        }
    }

    /// <summary>Elimina comentarios cuyo texto se borró por completo.</summary>
    public void PruneComments()
    {
        foreach (var c in Comments.ToList())
        {
            try
            {
                if (c.Start.CompareTo(c.End) >= 0 && new TextRange(c.Start, c.End).IsEmpty) Comments.Remove(c);
            }
            catch (ArgumentException)
            {
                Comments.Remove(c);
            }
        }
    }

    public IEnumerable<Paragraph> Headings() =>
        AllParagraphs(Document.Blocks).Where(p => Styles.Get(WriterProps.GetStyleId(p)).OutlineLevel > 0
                                                  && !IsInsideToc(p));

    public static bool IsInsideToc(DependencyObject element)
    {
        for (var e = element; e is not null; e = LogicalTreeHelper.GetParent(e))
            if (e is Section s && WriterProps.GetIsToc(s)) return true;
        return false;
    }

    public static IEnumerable<Paragraph> AllParagraphs(BlockCollection blocks)
    {
        foreach (var block in blocks)
        {
            switch (block)
            {
                case Paragraph p:
                    yield return p;
                    break;
                case Section s:
                    foreach (var x in AllParagraphs(s.Blocks)) yield return x;
                    break;
                case List l:
                    foreach (var item in l.ListItems)
                    foreach (var x in AllParagraphs(item.Blocks)) yield return x;
                    break;
                case Table t:
                    foreach (var group in t.RowGroups)
                    foreach (var row in group.Rows)
                    foreach (var cell in row.Cells)
                    foreach (var x in AllParagraphs(cell.Blocks)) yield return x;
                    break;
            }
        }
    }

    public static IEnumerable<Inline> AllInlines(BlockCollection blocks) =>
        AllParagraphs(blocks).SelectMany(p => StyleSet.Descendants(p.Inlines));

    /// <summary>Texto plano del párrafo sin marcas de lista ni objetos incrustados.</summary>
    public static string PlainText(Paragraph p) => Editing.ParagraphTextMap.Build(p).Text.Replace("￼", "");
}
