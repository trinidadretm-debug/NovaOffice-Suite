using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Xml.Linq;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.IO;

/// <summary>Abre textos de LibreOffice (.odt): estilos, listas, tablas, imágenes, vínculos, notas y página.</summary>
public sealed class OdtReader
{
    private readonly OdfPackage _package;
    private readonly WriterDocumentModel _model = new();

    private OdtReader(byte[] bytes) => _package = new OdfPackage(bytes);

    public static WriterDocumentModel Read(byte[] bytes)
    {
        var reader = new OdtReader(bytes);
        var body = reader._package.Body?.Element(Odf.Office + "text") ?? throw new InvalidDataException("El archivo no es un texto OpenDocument.");
        var model = reader._model;
        model.Title = reader._package.Title;
        model.Author = reader._package.Author;
        reader.ReadPage();
        reader.ReadBlocks(body, model.Document.Blocks);
        if (model.Document.Blocks.Count == 0) model.Document.Blocks.Add(model.NewParagraph(StyleSet.NormalId));
        model.RenumberFootnotes();
        model.FitTables();
        return model;
    }

    private void ReadPage()
    {
        var master = _package.Styles.Element(Odf.Office + "master-styles")?.Elements(Odf.Style + "master-page").FirstOrDefault();
        if (master is null) return;
        var layout = _package.Find("page-layout", (string?)master.Attribute(Odf.Style + "page-layout-name"))?.Element(Odf.Style + "page-layout-properties");
        double? Dip(string name) => Odf.Points((string?)layout?.Attribute(Odf.Fo + name)) is { } pt ? Units.PtToDip(pt) : null;
        var setup = _model.PageSetup;
        if (Dip("page-width") is { } width && Dip("page-height") is { } height)
        {
            setup.Paper = PageSetup.DetectPaper(Math.Min(width, height), Math.Max(width, height));
            setup.Orientation = width > height ? PageOrientation.Landscape : PageOrientation.Portrait;
        }
        var all = Dip("margin");
        double Margin(string name) => Math.Clamp(Dip("margin-" + name) ?? all ?? 96, 0, 400);
        (setup.MarginLeft, setup.MarginRight, setup.MarginTop, setup.MarginBottom) = (Margin("left"), Margin("right"), Margin("top"), Margin("bottom"));
        if (int.TryParse((string?)layout?.Element(Odf.Style + "columns")?.Attribute(Odf.Fo + "column-count"), out var columns)) setup.Columns = Math.Clamp(columns, 1, 4);

        string Line(string part) => string.Join(" ", master.Element(Odf.Style + part)?.Descendants(Odf.Text + "p").Select(p =>
        {
            var copy = new XElement(p);
            foreach (var field in copy.Descendants().Where(e => e.Name == Odf.Text + "page-number" || e.Name == Odf.Text + "page-count").ToList())
                field.ReplaceWith(new XText(field.Name == Odf.Text + "page-number" ? HeaderFooter.PageField : HeaderFooter.NumPagesField));
            return Odf.PlainText(copy);
        }).Where(t => t.Trim().Length > 0) ?? Array.Empty<string>()).Trim();
        _model.HeaderFooter.HeaderText = Line("header");
        _model.HeaderFooter.FooterText = Line("footer");
    }

    private void ReadBlocks(XElement parent, BlockCollection target)
    {
        foreach (var e in parent.Elements())
        {
            if (e.Name == Odf.Text + "p" || e.Name == Odf.Text + "h") ReadParagraph(e, target);
            else if (e.Name == Odf.Text + "list") ReadList(e, target, null, 0);
            else if (e.Name == Odf.Table + "table") ReadTable(e, target);
            else if (e.Name == Odf.Text + "table-of-content") ReadIndex(e, target);
            else if (e.Name == Odf.Text + "section" || e.Name == Odf.Text + "index-body" || e.Name.LocalName is "bibliography" or "alphabetical-index" or "illustration-index" or "table-index" or "index-title")
                ReadBlocks(e, target);
            else if (e.Name == Odf.Draw + "frame")
            {
                // Imagen anclada a la página, fuera de cualquier párrafo.
                var paragraph = _model.NewParagraph(StyleSet.NormalId);
                ReadFrame(e, paragraph.Inlines);
                if (paragraph.Inlines.Count > 0) target.Add(paragraph);
            }
        }
    }

    private void ReadIndex(XElement index, BlockCollection target)
    {
        var entries = new List<TocEntry>();
        foreach (var p in index.Element(Odf.Text + "index-body")?.Elements(Odf.Text + "p") ?? Enumerable.Empty<XElement>())
        {
            var parts = Odf.PlainText(p).Split('\t');
            var digits = _package.Chain("paragraph", (string?)p.Attribute(Odf.Text + "style-name"), false).Select(s => (string?)s.Attribute(Odf.Style + "name")).FirstOrDefault(n => n?.StartsWith("Contents_20_") == true);
            var level = digits is not null && char.IsDigit(digits[^1]) ? digits[^1] - '0' : 1;
            if (parts[0].Trim().Length > 0) entries.Add(new TocEntry(parts[0].Trim(), Math.Clamp(level, 1, 3), int.TryParse(parts[^1], out var page) ? page : null, null));
        }
        if (entries.Count > 0) target.Add(TocBuilder.CreateSection(_model, entries));
    }

    // ─────────────────────────────── Párrafos ───────────────────────────────

    private string StyleOf(XElement source, string? name)
    {
        if (source.Name == Odf.Text + "h")
            return (int.TryParse((string?)source.Attribute(Odf.Text + "outline-level"), out var level) ? level : 1) switch { <= 1 => StyleSet.Heading1Id, 2 => StyleSet.Heading2Id, _ => StyleSet.Heading3Id };
        foreach (var style in _package.Chain("paragraph", name, includeDefault: false))
            switch (((string?)style.Attribute(Odf.Style + "name"))?.Replace("_20_", " "))
            {
                case "Title": return StyleSet.TitleId;
                case "Heading 1": return StyleSet.Heading1Id;
                case "Heading 2": return StyleSet.Heading2Id;
                case "Heading 3": return StyleSet.Heading3Id;
                case "Quotations": return StyleSet.QuoteId;
            }
        return StyleSet.NormalId;
    }

    private Paragraph ReadParagraph(XElement source, BlockCollection target)
    {
        var name = (string?)source.Attribute(Odf.Text + "style-name");
        var styleId = StyleOf(source, name);
        var paragraph = new Paragraph();
        target.Add(paragraph);
        _model.Styles.Apply(paragraph, styleId, clearDirect: false);

        // En los títulos manda el estilo de NovaWriter; el formato directo (estilos automáticos) sí se respeta.
        string? Prop(XName property) => _package.Property("paragraph", name, property, includeDefault: false);
        switch (Prop(Odf.Fo + "text-align"))
        {
            case "center": paragraph.TextAlignment = TextAlignment.Center; break;
            case "end" or "right": paragraph.TextAlignment = TextAlignment.Right; break;
            case "justify": paragraph.TextAlignment = TextAlignment.Justify; break;
        }
        var margin = paragraph.Margin;
        double? Dip(string property) => Odf.Points(Prop(Odf.Fo + property)) is { } pt ? Math.Clamp(Units.PtToDip(pt), -400, 800) : null;
        margin.Left = Math.Max(0, Dip("margin-left") ?? margin.Left);
        margin.Right = Math.Max(0, Dip("margin-right") ?? margin.Right);
        if (styleId == StyleSet.NormalId)
        {
            margin.Top = Math.Max(0, Dip("margin-top") ?? margin.Top);
            margin.Bottom = Math.Max(0, Dip("margin-bottom") ?? margin.Bottom);
        }
        paragraph.Margin = margin;
        if (Dip("text-indent") is { } indent and not 0) paragraph.TextIndent = indent;
        if (Prop(Odf.Fo + "line-height") is { } line && line.EndsWith('%') && double.TryParse(line[..^1], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var percent) && percent is > 50 and < 500)
            StyleSet.ApplyLineSpacing(paragraph, percent / 100);
        if (Prop(Odf.Fo + "break-before") == "page") paragraph.BreakPageBefore = true;

        var ends = true; // al principio del párrafo no hay espacios
        ReadInlines(source, paragraph.Inlines, new[] { ("paragraph", styleId == StyleSet.NormalId ? name : AutomaticOnly(name)) }, ref ends);
        return paragraph;
    }

    /// <summary>De un título sólo cuenta el formato puesto a mano, no el de los estilos de LibreOffice.</summary>
    private string? AutomaticOnly(string? name) =>
        _package.Find("paragraph", name)?.Parent?.Name == Odf.Office + "automatic-styles" && _package.Find("paragraph", name)?.Element(Odf.Style + "text-properties") is not null ? name : null;

    private void ReadInlines(XElement parent, InlineCollection target, (string Family, string? Name)[] styles, ref bool afterSpace)
    {
        foreach (var node in parent.Nodes())
        {
            if (node is XText text)
            {
                var value = Odf.Collapse(text.Value, afterSpace);
                if (value.Length == 0) continue;
                afterSpace = value[^1] == ' ';
                AddRun(target, value, styles);
                continue;
            }
            if (node is not XElement e) continue;
            var kind = e.Name.LocalName;
            if (e.Name.Namespace == Odf.Draw)
            {
                ReadFrame(e, target);
                afterSpace = false;
            }
            else if (e.Name == Odf.Office + "annotation" || e.Name == Odf.Office + "annotation-end") { }
            else if (kind == "s")
            {
                AddRun(target, new string(' ', Odf.Count(e, Odf.Text + "c", 1000)), styles);
                afterSpace = false;
            }
            else if (kind == "tab")
            {
                AddRun(target, "\t", styles);
                afterSpace = false;
            }
            else if (kind == "line-break")
            {
                target.Add(new LineBreak());
                afterSpace = true;
            }
            else if (kind == "a" && Uri.TryCreate((string?)e.Attribute(Odf.Xlink + "href"), UriKind.Absolute, out var uri))
            {
                var link = new Hyperlink { NavigateUri = uri };
                ReadInlines(e, link.Inlines, styles, ref afterSpace);
                if (link.Inlines.Count > 0) target.Add(link);
            }
            else if (kind == "note") ReadNote(e, target);
            else if (kind == "span") ReadInlines(e, target, styles.Append(("text", (string?)e.Attribute(Odf.Text + "style-name"))).ToArray(), ref afterSpace);
            else ReadInlines(e, target, styles, ref afterSpace); // campos, marcadores, ruby…: su texto
        }
    }

    private void AddRun(InlineCollection target, string text, (string Family, string? Name)[] styles)
    {
        var run = new Run(text);
        string? Prop(XName property)
        {
            for (var i = styles.Length - 1; i >= 0; i--)
                if (_package.Property(styles[i].Family, styles[i].Name, property, includeDefault: false) is { } value) return value;
            return null;
        }
        if (Prop(Odf.Fo + "font-weight") is { } weight) run.FontWeight = weight is "bold" or "600" or "700" or "800" or "900" ? FontWeights.Bold : FontWeights.Normal;
        if (Prop(Odf.Fo + "font-style") is { } slant) run.FontStyle = slant is "italic" or "oblique" ? FontStyles.Italic : FontStyles.Normal;
        if (Odf.Points(Prop(Odf.Fo + "font-size")) is { } size and >= 1 and <= 400) run.FontSize = Units.PtToDip(size);
        if ((Prop(Odf.Style + "font-name") ?? Prop(Odf.Fo + "font-family")) is { Length: > 0 } font) run.FontFamily = new FontFamily(font.Trim('\''));
        if (Odf.Color(Prop(Odf.Fo + "color")) is { } color) run.Foreground = Brush(color);
        if (Odf.Color(Prop(Odf.Fo + "background-color")) is { } back && styles[^1].Family == "text") run.Background = Brush(back);
        var decorations = new TextDecorationCollection();
        if (Prop(Odf.Style + "text-underline-style") is not (null or "none")) decorations.Add(TextDecorations.Underline);
        if (Prop(Odf.Style + "text-line-through-style") is not (null or "none")) decorations.Add(TextDecorations.Strikethrough);
        if (decorations.Count > 0) run.TextDecorations = decorations;
        if (Prop(Odf.Style + "text-position") is { } position)
        {
            if (position.StartsWith("super") || position[0] is >= '1' and <= '9') run.BaselineAlignment = BaselineAlignment.Superscript;
            else if (position.StartsWith("sub") || position[0] == '-') run.BaselineAlignment = BaselineAlignment.Subscript;
        }
        target.Add(run);
    }

    private static SolidColorBrush Brush(string color) => new((Color)ColorConverter.ConvertFromString(color));

    private void ReadNote(XElement note, InlineCollection target)
    {
        var text = string.Join("\n", note.Element(Odf.Text + "note-body")?.Elements().Select(Odf.PlainText) ?? Array.Empty<string>()).Trim();
        var id = _model.NextFootnoteId();
        var marker = FootnoteController.CreateMarker(id, "0");
        target.Add(marker);
        _model.Footnotes.Add(new Footnote(id, text, marker, isEndnote: (string?)note.Attribute(Odf.Text + "note-class") == "endnote"));
    }

    private void ReadFrame(XElement frame, InlineCollection target)
    {
        double Size(string name, double fallback) => Odf.Points((string?)frame.Attribute(Odf.Svg + name)) is { } pt and > 0 ? Units.PtToDip(pt) : fallback;
        // Un marco puede traer la misma imagen en varios formatos: vale la primera que exista.
        foreach (var image in frame.Elements(Odf.Draw + "image"))
            if (_package.File((string?)image.Attribute(Odf.Xlink + "href")) is { Length: > 0 } data)
            {
                target.Add(ImageFactory.CreateInline(data, OdfPackage.ImageType(data), Math.Min(Size("width", 200), 2000), Math.Min(Size("height", 150), 2000)));
                return;
            }
        // Cuadro de texto o forma: NovaWriter no los tiene, pero su texto no se pierde.
        var lines = frame.Descendants().Where(e => e.Name == Odf.Text + "p" || e.Name == Odf.Text + "h").Select(Odf.PlainText).Where(t => t.Length > 0).ToList();
        for (var i = 0; i < lines.Count; i++)
        {
            if (i > 0 || target.Count > 0) target.Add(new LineBreak());
            target.Add(new Run(lines[i]));
        }
    }

    // ─────────────────────────────── Listas y tablas ───────────────────────────────

    private void ReadList(XElement source, BlockCollection target, string? inheritedStyle, int level)
    {
        var styleName = (string?)source.Attribute(Odf.Text + "style-name") ?? inheritedStyle;
        var definition = _package.Find("list-style", styleName)?.Elements().FirstOrDefault(e => (string?)e.Attribute(Odf.Text + "level") == (level + 1).ToString());
        var marker = definition?.Name.LocalName == "list-level-style-number"
            ? (string?)definition.Attribute(Odf.Style + "num-format") switch
            {
                "a" => TextMarkerStyle.LowerLatin, "A" => TextMarkerStyle.UpperLatin, "i" => TextMarkerStyle.LowerRoman, "I" => TextMarkerStyle.UpperRoman, "" => TextMarkerStyle.None, _ => TextMarkerStyle.Decimal,
            }
            : (level % 3) switch { 1 => TextMarkerStyle.Circle, 2 => TextMarkerStyle.Square, _ => TextMarkerStyle.Disc };
        var start = definition is null ? 1 : Odf.Count(definition, Odf.Text + "start-value", 100000);
        var list = new List { MarkerStyle = marker, StartIndex = start, Margin = new Thickness(0), Padding = new Thickness(24, 0, 0, 0) };
        // La numeración que sigue a la de una lista anterior del mismo estilo.
        if ((string?)source.Attribute(Odf.Text + "continue-numbering") == "true" && target.OfType<List>().LastOrDefault() is { } previous && previous.MarkerStyle == marker)
            list.StartIndex = previous.StartIndex + previous.ListItems.Count;

        foreach (var item in source.Elements().Where(e => e.Name == Odf.Text + "list-item" || e.Name == Odf.Text + "list-header"))
        {
            var entry = new ListItem();
            list.ListItems.Add(entry);
            foreach (var child in item.Elements())
            {
                if (child.Name == Odf.Text + "list") ReadList(child, entry.Blocks, styleName, level + 1);
                else if (child.Name == Odf.Text + "p" || child.Name == Odf.Text + "h") ReadParagraph(child, entry.Blocks).Margin = new Thickness(0, 0, 0, 4);
            }
            if (entry.Blocks.Count == 0) entry.Blocks.Add(_model.NewParagraph(StyleSet.NormalId));
        }
        // Títulos numerados: LibreOffice los guarda dentro de una lista, pero son títulos.
        var headings = list.ListItems.SelectMany(i => i.Blocks).ToList();
        if (headings.Count > 0 && headings.All(b => b is Paragraph p && WriterProps.GetStyleId(p).StartsWith("Heading")))
            foreach (var item in list.ListItems.ToList())
            foreach (var block in item.Blocks.ToList())
            {
                item.Blocks.Remove(block);
                target.Add(block);
            }
        else if (list.ListItems.Count > 0) target.Add(list);
    }

    private void ReadTable(XElement source, BlockCollection target)
    {
        var table = new Table { CellSpacing = 0, BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5) };
        foreach (var column in source.Descendants(Odf.Table + "table-column").Where(c => c.Ancestors(Odf.Table + "table").First() == source))
        {
            var width = Odf.Points(_package.Property("table-column", (string?)column.Attribute(Odf.Table + "style-name"), Odf.Style + "column-width"));
            for (var i = Odf.Count(column, Odf.Table + "number-columns-repeated", 100); i > 0; i--)
                table.Columns.Add(width is { } w and > 0 ? new TableColumn { Width = new GridLength(Units.PtToDip(w)) } : new TableColumn());
        }
        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        foreach (var tr in source.Descendants(Odf.Table + "table-row").Where(r => r.Ancestors(Odf.Table + "table").First() == source))
        {
            var row = new TableRow();
            group.Rows.Add(row);
            // Las celdas tapadas por una combinada (covered-table-cell) no existen aparte en WPF.
            foreach (var tc in tr.Elements(Odf.Table + "table-cell"))
            {
                var cell = new TableCell
                {
                    ColumnSpan = Odf.Count(tc, Odf.Table + "number-columns-spanned", 100), RowSpan = Odf.Count(tc, Odf.Table + "number-rows-spanned", 1000),
                    BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5), Padding = new Thickness(5, 3, 5, 3),
                };
                if (Odf.Color(_package.Property("table-cell", (string?)tc.Attribute(Odf.Table + "style-name"), Odf.Fo + "background-color")) is { } fill) cell.Background = Brush(fill);
                row.Cells.Add(cell);
                ReadBlocks(tc, cell.Blocks);
                if (cell.Blocks.Count == 0) cell.Blocks.Add(_model.NewParagraph(StyleSet.NormalId));
            }
        }
        // Una celda no puede bajar más allá de la última fila.
        for (var r = 0; r < group.Rows.Count; r++)
            foreach (var cell in group.Rows[r].Cells) cell.RowSpan = Math.Min(cell.RowSpan, group.Rows.Count - r);
        if (group.Rows.Any(r => r.Cells.Count > 0)) target.Add(table);
    }
}
