using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace NovaOffice.Writer.IO;

/// <summary>
/// Importa un .docx a <see cref="WriterDocumentModel"/>. Admite documentos creados por Word
/// en cualquier idioma (los estilos se reconocen por su nombre interno), listas multinivel,
/// tablas, imágenes, hipervínculos, comentarios, control de cambios, notas al pie,
/// encabezados/pies y configuración de página. Debe llamarse en el hilo de la interfaz.
/// </summary>
public sealed class DocxReader
{
    private readonly WriterDocumentModel _model = new();
    private readonly Dictionary<string, string> _styleMap = new(StringComparer.Ordinal);
    private readonly Dictionary<int, (int AbstractId, Dictionary<int, (string Format, int Start)> Levels)> _numbering = new();
    private readonly Dictionary<string, (string Author, DateTime Date, string Text)> _comments = new();
    private readonly Dictionary<string, TextPointer> _commentStarts = new();
    private readonly Dictionary<long, string> _footnoteTexts = new();
    private readonly Dictionary<long, string> _endnoteTexts = new();
    private readonly StringBuilder _fieldCode = new();
    private object? _fieldTag;
    private Run? _fieldRun;
    private MainDocumentPart _main = null!;
    private bool _pendingPageBreak;
    private bool _inFieldCode;

    // Estado de listas: numId activo y pila de List por nivel.
    private int? _currentNumId;
    private readonly List<List> _listStack = new();

    public static WriterDocumentModel Read(byte[] bytes)
    {
        using var ms = new MemoryStream(bytes, writable: false);
        return Read(ms);
    }

    public static WriterDocumentModel Read(Stream stream)
    {
        try
        {
            using var doc = WordprocessingDocument.Open(stream, false);
            return new DocxReader().ReadCore(doc);
        }
        catch (OpenXmlPackageException ex)
        {
            throw new InvalidDataException("El archivo no es un documento de Word válido o está dañado.", ex);
        }
        catch (Exception ex) when (ex is not (InvalidDataException or OutOfMemoryException))
        {
            // XML mal formado, valores imposibles, partes que faltan…
            throw new InvalidDataException("El archivo no es un documento de Word válido o está dañado.", ex);
        }
    }

    private WriterDocumentModel ReadCore(WordprocessingDocument doc)
    {
        _main = doc.MainDocumentPart ?? throw new InvalidDataException("El documento no tiene contenido.");
        ReadStyles();
        ReadNumbering();
        ReadComments();
        ReadFootnotes();
        _model.Sources.AddRange(BibliographyPart.Read(_main));
        _model.ApplyDocumentDefaults();
        _model.Title = doc.PackageProperties.Title ?? "";
        _model.Author = doc.PackageProperties.Creator ?? "";

        var body = _main.Document?.Body;
        if (body is not null)
        {
            foreach (var element in body.ChildElements) ReadBodyElement(element, _model.Document.Blocks);
            var sect = body.Elements<W.SectionProperties>().LastOrDefault()
                       ?? body.Descendants<W.SectionProperties>().LastOrDefault();
            if (sect is not null) ReadSection(sect);
        }

        if (_model.Document.Blocks.Count == 0) _model.Document.Blocks.Add(_model.NewParagraph(StyleSet.NormalId));
        _model.RenumberFootnotes();
        _model.FitTables();
        return _model;
    }

    // ─────────────────────────────── Estilos y numeración ───────────────────────────────

    private void ReadStyles()
    {
        var styles = _main.StyleDefinitionsPart?.Styles;
        if (styles is null) return;

        var defaults = styles.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle;
        var defaultFont = defaults?.RunFonts?.Ascii?.Value;
        var defaultSize = ParseHalfPoints(defaults?.FontSize?.Val?.Value);
        var normal = _model.Styles.Normal;
        if (defaultFont is not null) normal.FontFamily = defaultFont;
        if (defaultSize is not null) normal.FontSizePt = defaultSize.Value;

        foreach (var style in styles.Elements<W.Style>())
        {
            if (style.Type?.Value != W.StyleValues.Paragraph || style.StyleId?.Value is not { } id) continue;
            var ours = StyleSet.FromWordName(style.StyleName?.Val?.Value) ?? StyleSet.FromWordName(id);
            if (ours is null) continue;
            _styleMap[id] = ours;

            var def = _model.Styles.Get(ours);
            var rpr = style.StyleRunProperties;
            if (rpr?.RunFonts?.Ascii?.Value is { } font) def.FontFamily = font;
            else if (ours != StyleSet.NormalId && defaultFont is not null && rpr?.RunFonts?.AsciiTheme is not null) def.FontFamily = defaultFont;
            if (ParseHalfPoints(rpr?.FontSize?.Val?.Value) is { } size) def.FontSizePt = size;
            if (rpr?.Bold is not null) def.Bold = rpr.Bold.Val?.Value ?? true;
            if (rpr?.Italic is not null) def.Italic = rpr.Italic.Val?.Value ?? true;
            if (rpr?.Color?.Val?.Value is { } color && color != "auto") def.Color = "#" + color;

            var ppr = style.StyleParagraphProperties;
            if (ppr?.SpacingBetweenLines is { } sp)
            {
                if (TwipsPt(sp.Before?.Value) is { } before) def.SpaceBeforePt = before;
                if (TwipsPt(sp.After?.Value) is { } after) def.SpaceAfterPt = after;
                if (LineMultiplier(sp) is { } line) def.LineSpacing = line;
            }
            if (TwipsPt(ppr?.Indentation?.Left?.Value) is { } indent) def.IndentLeftPt = indent;
            if (ppr?.Justification?.Val?.Value == W.JustificationValues.Center) def.Alignment = TextAlignment.Center;
        }
    }

    private void ReadNumbering()
    {
        var numbering = _main.NumberingDefinitionsPart?.Numbering;
        if (numbering is null) return;
        var abstracts = new Dictionary<int, Dictionary<int, (string, int)>>();
        foreach (var a in numbering.Elements<W.AbstractNum>())
        {
            if (a.AbstractNumberId?.Value is not { } aid) continue;
            var levels = new Dictionary<int, (string, int)>();
            foreach (var level in a.Elements<W.Level>())
            {
                var index = level.LevelIndex?.Value ?? 0;
                var fmt = level.NumberingFormat?.Val?.InnerText ?? "bullet";
                levels[index] = (fmt, level.StartNumberingValue?.Val?.Value ?? 1);
            }
            abstracts[aid] = levels;
        }
        foreach (var n in numbering.Elements<W.NumberingInstance>())
        {
            if (n.NumberID?.Value is not { } nid || n.AbstractNumId?.Val?.Value is not { } aid) continue;
            _numbering[nid] = (aid, abstracts.GetValueOrDefault(aid) ?? new Dictionary<int, (string, int)>());
        }
    }

    private void ReadComments()
    {
        var comments = _main.WordprocessingCommentsPart?.Comments;
        if (comments is null) return;
        foreach (var c in comments.Elements<W.Comment>())
        {
            if (c.Id?.Value is not { } id) continue;
            var text = string.Join("\n", c.Elements<W.Paragraph>().Select(p => string.Concat(p.Descendants<W.Text>().Select(t => t.Text))));
            _comments[id] = (c.Author?.Value ?? "", c.Date?.Value ?? DateTime.Now, text);
        }
    }

    private void ReadFootnotes()
    {
        static string TextOf(OpenXmlElement note) =>
            string.Join("\n", note.Elements<W.Paragraph>().Select(p => string.Concat(p.Descendants<W.Text>().Select(t => t.Text)))).Trim();
        foreach (var f in _main.FootnotesPart?.Footnotes?.Elements<W.Footnote>() ?? Enumerable.Empty<W.Footnote>())
            if (f.Id?.Value is { } id && id > 0) _footnoteTexts[id] = TextOf(f);
        foreach (var e in _main.EndnotesPart?.Endnotes?.Elements<W.Endnote>() ?? Enumerable.Empty<W.Endnote>())
            if (e.Id?.Value is { } id && id > 0) _endnoteTexts[id] = TextOf(e);
    }

    private void AddNote(InlineCollection target, string text, bool endnote)
    {
        // Identificador propio: en Word las notas al pie y al final se numeran por separado y podrían coincidir.
        var id = _model.NextFootnoteId();
        var marker = FootnoteController.CreateMarker(id, "0");
        target.Add(marker);
        _model.Footnotes.Add(new Footnote(id, text, marker, endnote));
    }

    // ─────────────────────────────── Cuerpo ───────────────────────────────

    private void ReadBodyElement(OpenXmlElement element, BlockCollection target)
    {
        switch (element)
        {
            case W.Paragraph p:
                ReadParagraph(p, target);
                break;
            case W.Table t:
                EndList();
                ReadTable(t, target);
                break;
            case W.SdtBlock sdt:
                var gallery = sdt.SdtProperties?.Descendants<W.DocPartGallery>().FirstOrDefault()?.Val?.Value;
                if (gallery is not null && gallery.Contains("Table of Contents", StringComparison.OrdinalIgnoreCase))
                {
                    EndList();
                    ReadToc(sdt, target);
                }
                else if (gallery is not null && gallery.Contains("Bibliograph", StringComparison.OrdinalIgnoreCase) && sdt.SdtContentBlock is { } entries && sdt.Parent is W.Body)
                {
                    EndList();
                    var section = new Section();
                    WriterProps.SetIsBibliography(section, true);
                    target.Add(section);
                    foreach (var child in entries.ChildElements) ReadBodyElement(child, section.Blocks);
                    EndList();
                    if (section.Blocks.Count == 0) target.Remove(section);
                }
                else if (sdt.SdtContentBlock is { } content)
                {
                    foreach (var child in content.ChildElements) ReadBodyElement(child, target);
                }
                break;
            case W.CustomXmlBlock custom:
                foreach (var child in custom.ChildElements) ReadBodyElement(child, target);
                break;
        }
    }

    private void ReadParagraph(W.Paragraph source, BlockCollection target)
    {
        var props = source.ParagraphProperties;
        var styleId = props?.ParagraphStyleId?.Val?.Value is { } sid && _styleMap.TryGetValue(sid, out var mapped) ? mapped : StyleSet.NormalId;
        var paragraph = new Paragraph();

        // Primero se inserta en el documento: así los TextPointer de los comentarios son válidos.
        var numPr = props?.NumberingProperties;
        var numId = numPr?.NumberingId?.Val?.Value;
        if (numId is > 0 && _numbering.ContainsKey(numId.Value))
            AddToList(paragraph, numId.Value, numPr!.NumberingLevelReference?.Val?.Value ?? 0, target);
        else
        {
            EndList();
            target.Add(paragraph);
        }

        _model.Styles.Apply(paragraph, styleId, clearDirect: false);
        ApplyParagraphProperties(paragraph, props, inList: numId is > 0);
        if (_pendingPageBreak)
        {
            paragraph.BreakPageBefore = true;
            _pendingPageBreak = false;
        }

        foreach (var child in source.ChildElements) ReadInlineElement(child, paragraph.Inlines, paragraph, null);
    }

    private void ApplyParagraphProperties(Paragraph p, W.ParagraphProperties? props, bool inList)
    {
        if (props is null) return;
        if (props.PageBreakBefore is not null && (props.PageBreakBefore.Val?.Value ?? true)) p.BreakPageBefore = true;

        var margin = p.Margin;
        if (props.SpacingBetweenLines is { } sp)
        {
            if (TwipsDip(sp.Before?.Value) is { } before) margin.Top = before;
            if (TwipsDip(sp.After?.Value) is { } after) margin.Bottom = after;
            if (LineMultiplier(sp) is { } line) StyleSet.ApplyLineSpacing(p, line);
        }
        if (props.Indentation is { } ind && !inList)
        {
            if (TwipsDip(ind.Left?.Value ?? ind.Start?.Value) is { } left) margin.Left = left;
            if (TwipsDip(ind.Right?.Value ?? ind.End?.Value) is { } right) margin.Right = right;
            if (TwipsDip(ind.FirstLine?.Value) is { } first) p.TextIndent = first;
            if (TwipsDip(ind.Hanging?.Value) is { } hanging) p.TextIndent = -hanging;
        }
        p.Margin = margin;

        var jc = props.Justification?.Val?.Value;
        if (jc == W.JustificationValues.Center) p.TextAlignment = TextAlignment.Center;
        else if (jc == W.JustificationValues.Right || jc == W.JustificationValues.End) p.TextAlignment = TextAlignment.Right;
        else if (jc == W.JustificationValues.Both || jc == W.JustificationValues.Distribute) p.TextAlignment = TextAlignment.Justify;
        else if (jc == W.JustificationValues.Left || jc == W.JustificationValues.Start) p.TextAlignment = TextAlignment.Left;
    }

    private void AddToList(Paragraph paragraph, int numId, int level, BlockCollection target)
    {
        level = Math.Clamp(level, 0, 8);
        var levels = _numbering[numId].Levels;
        if (_currentNumId != numId || _listStack.Count == 0)
        {
            EndList();
            var top = NewList(levels, 0);
            target.Add(top);
            _listStack.Add(top);
            _currentNumId = numId;
        }

        while (_listStack.Count > level + 1) _listStack.RemoveAt(_listStack.Count - 1);
        while (_listStack.Count < level + 1)
        {
            var parent = _listStack[^1];
            if (parent.ListItems.Count == 0) parent.ListItems.Add(new ListItem());
            var nested = NewList(levels, _listStack.Count);
            parent.ListItems.LastListItem.Blocks.Add(nested);
            _listStack.Add(nested);
        }

        var item = new ListItem();
        _listStack[^1].ListItems.Add(item);
        item.Blocks.Add(paragraph);
    }

    private static List NewList(Dictionary<int, (string Format, int Start)> levels, int level)
    {
        var (format, start) = levels.TryGetValue(level, out var l) ? l : ("bullet", 1);
        var marker = format switch
        {
            "decimal" or "decimalZero" => TextMarkerStyle.Decimal,
            "lowerLetter" => TextMarkerStyle.LowerLatin,
            "upperLetter" => TextMarkerStyle.UpperLatin,
            "lowerRoman" => TextMarkerStyle.LowerRoman,
            "upperRoman" => TextMarkerStyle.UpperRoman,
            "none" => TextMarkerStyle.None,
            _ => level % 3 == 1 ? TextMarkerStyle.Circle : level % 3 == 2 ? TextMarkerStyle.Square : TextMarkerStyle.Disc,
        };
        return new List { MarkerStyle = marker, StartIndex = Math.Max(1, start), Margin = new Thickness(0, 0, 0, 0), Padding = new Thickness(24, 0, 0, 0) };
    }

    private void EndList()
    {
        _currentNumId = null;
        _listStack.Clear();
    }

    private void ReadTable(W.Table source, BlockCollection target)
    {
        var table = new Table { CellSpacing = 0, BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5) };
        target.Add(table);
        var gridWidths = source.GetFirstChild<W.TableGrid>()?.Elements<W.GridColumn>()
            .Select(c => TwipsDip(c.Width?.Value) ?? 100).ToList() ?? new List<double>();
        foreach (var w in gridWidths) table.Columns.Add(new TableColumn { Width = new GridLength(w) });

        var group = new TableRowGroup();
        var merged = new Dictionary<int, TableCell>(); // columna → celda combinada que sigue abierta
        table.RowGroups.Add(group);
        foreach (var tr in source.Elements<W.TableRow>())
        {
            var row = new TableRow();
            group.Rows.Add(row);
            var column = (int)(tr.TableRowProperties?.GetFirstChild<W.GridBefore>()?.Val?.Value ?? 0);
            foreach (var tc in tr.Elements<W.TableCell>())
            {
                var span = tc.TableCellProperties?.GridSpan?.Val?.Value ?? 1;
                var at = column;
                column += Math.Max(1, span);
                if (tc.TableCellProperties?.VerticalMerge is { } merge && merge.Val?.Value != W.MergedCellValues.Restart)
                {
                    // Continuación de una celda combinada hacia abajo: en WPF es la misma celda, más alta.
                    if (merged.TryGetValue(at, out var top))
                    {
                        top.RowSpan++;
                        continue;
                    }
                }
                else merged.Remove(at);
                var cell = new TableCell { ColumnSpan = Math.Max(1, span), BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5), Padding = new Thickness(5, 3, 5, 3) };
                if (tc.TableCellProperties?.Shading?.Fill?.Value is { } fill && fill != "auto" && TryColor(fill, out var bg))
                    cell.Background = new SolidColorBrush(bg);
                if (tc.TableCellProperties?.VerticalMerge is not null) merged[at] = cell;
                row.Cells.Add(cell);
                foreach (var child in tc.ChildElements) ReadBodyElement(child, cell.Blocks);
                EndList();
                if (cell.Blocks.Count == 0) cell.Blocks.Add(_model.NewParagraph(StyleSet.NormalId));
            }
        }
        if (table.Columns.Count == 0)
        {
            var count = group.Rows.Select(r => r.Cells.Sum(c => c.ColumnSpan)).DefaultIfEmpty(1).Max();
            for (var i = 0; i < count; i++) table.Columns.Add(new TableColumn());
        }
    }

    private void ReadToc(W.SdtBlock sdt, BlockCollection target)
    {
        var entries = new List<TocEntry>();
        foreach (var p in sdt.Descendants<W.Paragraph>())
        {
            var styleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "";
            var level = styleId.Length > 3 && styleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase)
                        && int.TryParse(styleId[^1..], out var lv) ? lv : 0;
            if (level == 0) continue;
            var text = new StringBuilder();
            var tabbed = false;
            var page = new StringBuilder();
            foreach (var node in p.Descendants())
            {
                if (node is W.TabChar) tabbed = true;
                else if (node is W.Text t && t.Parent?.Parent is not W.FieldCode) (tabbed ? page : text).Append(t.Text);
            }
            entries.Add(new TocEntry(text.ToString().Trim(), level, int.TryParse(page.ToString().Trim(), out var n) ? n : null, null));
        }
        var section = TocBuilder.CreateSection(_model, entries);
        target.Add(section);
    }

    // ─────────────────────────────── En línea ───────────────────────────────

    private void ReadInlineElement(OpenXmlElement element, InlineCollection target, TextElement container, TrackedChange? change)
    {
        switch (element)
        {
            case W.Run r:
                ReadRun(r, target, container, change);
                break;
            case W.Hyperlink h:
                var link = new Hyperlink();
                target.Add(link);
                if (h.Id?.Value is { } rid && _main.HyperlinkRelationships.FirstOrDefault(x => x.Id == rid) is { } rel)
                    link.NavigateUri = rel.Uri;
                foreach (var child in h.ChildElements) ReadInlineElement(child, link.Inlines, link, change);
                break;
            case W.InsertedRun ins:
                var insChange = new TrackedChange(TrackedChangeKind.Insert, ins.Author?.Value ?? "", ins.Date?.Value ?? DateTime.Now);
                foreach (var child in ins.ChildElements) ReadInlineElement(child, target, container, insChange);
                break;
            case W.DeletedRun del:
                var delChange = new TrackedChange(TrackedChangeKind.Delete, del.Author?.Value ?? "", del.Date?.Value ?? DateTime.Now);
                foreach (var child in del.ChildElements) ReadInlineElement(child, target, container, delChange);
                break;
            case W.SimpleField field:
                _fieldTag = FieldCode.Parse(field.Instruction?.Value ?? "");
                _fieldRun = null;
                foreach (var child in field.ChildElements) ReadInlineElement(child, target, container, change);
                _fieldTag = null;
                break;
            case W.SdtRun sdt when sdt.SdtContentRun is { } content:
                foreach (var child in content.ChildElements) ReadInlineElement(child, target, container, change);
                break;
            case W.CustomXmlRun custom:
                foreach (var child in custom.ChildElements) ReadInlineElement(child, target, container, change);
                break;
            case W.CommentRangeStart start when start.Id?.Value is { } id:
                _commentStarts[id] = container.ContentEnd.GetPositionAtOffset(0, LogicalDirection.Backward)!;
                break;
            case W.CommentRangeEnd end when end.Id?.Value is { } id:
                if (_comments.TryGetValue(id, out var info) && int.TryParse(id, out var numeric))
                {
                    var startPointer = _commentStarts.GetValueOrDefault(id) ?? container.ContentStart;
                    var endPointer = container.ContentEnd.GetPositionAtOffset(0, LogicalDirection.Backward)!;
                    _model.Comments.Add(new DocComment(numeric, info.Author, info.Date, info.Text, startPointer, endPointer));
                }
                break;
        }
    }

    private void ReadRun(W.Run source, InlineCollection target, TextElement container, TrackedChange? change)
    {
        var rpr = source.RunProperties;
        var text = new StringBuilder();

        void Flush()
        {
            if (text.Length == 0) return;
            if (_fieldTag is not null && _fieldRun is not null)
            {
                // Word parte a veces el resultado de un campo en varios trozos: sigue siendo un solo campo.
                _fieldRun.Text += text.ToString();
                text.Clear();
                return;
            }
            var run = new Run(text.ToString());
            target.Add(run);
            ApplyRunProperties(run, rpr);
            if (_fieldTag is not null)
            {
                run.Tag = _fieldTag;
                _fieldRun = run;
                if (_fieldTag is MergeField) run.Background = new SolidColorBrush(Color.FromRgb(0xE3, 0xEC, 0xF8));
            }
            else if (change is not null) TrackChangesController.MarkRun(run, change);
            text.Clear();
        }

        foreach (var child in source.ChildElements)
        {
            switch (child)
            {
                case W.FieldChar fc:
                    Flush();
                    if (fc.FieldCharType?.Value == W.FieldCharValues.Begin)
                    {
                        _inFieldCode = true;
                        _fieldCode.Clear();
                    }
                    else if (fc.FieldCharType?.Value == W.FieldCharValues.Separate)
                    {
                        _inFieldCode = false;
                        _fieldTag = FieldCode.Parse(_fieldCode.ToString());
                        _fieldRun = null;
                    }
                    else if (fc.FieldCharType?.Value == W.FieldCharValues.End)
                    {
                        _inFieldCode = false;
                        _fieldTag = null;
                    }
                    break;
                case W.FieldCode code:
                    if (_inFieldCode) _fieldCode.Append(code.Text);
                    break;
                case W.Text t when !_inFieldCode:
                    text.Append(t.Text);
                    break;
                case W.DeletedText dt:
                    text.Append(dt.Text);
                    break;
                case W.TabChar:
                    text.Append('\t');
                    break;
                case W.NoBreakHyphen:
                    text.Append('‑');
                    break;
                case W.SymbolChar sym when sym.Char?.Value is { } code && int.TryParse(code, NumberStyles.HexNumber, null, out var cp):
                    text.Append(cp >= 0xF000 ? '•' : (char)cp);
                    break;
                case W.Break br:
                    Flush();
                    if (br.Type?.Value == W.BreakValues.Page) _pendingPageBreak = true;
                    else target.Add(new LineBreak());
                    break;
                case W.CarriageReturn:
                    Flush();
                    target.Add(new LineBreak());
                    break;
                case W.Drawing drawing:
                    Flush();
                    if (ReadDrawing(drawing) is { } ui) target.Add(ui);
                    break;
                case AlternateContent alternate when alternate.GetFirstChild<AlternateContentChoice>()?.GetFirstChild<W.Drawing>() is { } modern && modern.Descendants<A.Blip>().Any():
                    Flush();
                    if (ReadDrawing(modern) is { } picture) target.Add(picture);
                    break;
                case W.Picture or W.EmbeddedObject:
                    Flush();
                    if (ReadVmlImage(child) is { } old) target.Add(old);
                    break;
                case W.FootnoteReference fref when fref.Id?.Value is { } fid:
                    Flush();
                    AddNote(target, _footnoteTexts.GetValueOrDefault(fid) ?? "", endnote: false);
                    break;
                case W.EndnoteReference eref when eref.Id?.Value is { } eid:
                    Flush();
                    AddNote(target, _endnoteTexts.GetValueOrDefault(eid) ?? "", endnote: true);
                    break;
            }
        }
        Flush();
    }

    private static void ApplyRunProperties(Run run, W.RunProperties? rpr)
    {
        if (rpr is null) return;
        if (rpr.RunFonts?.Ascii?.Value is { } font) run.FontFamily = new FontFamily(font);
        if (rpr.Bold is not null) run.FontWeight = (rpr.Bold.Val?.Value ?? true) ? FontWeights.Bold : FontWeights.Normal;
        if (rpr.Italic is not null) run.FontStyle = (rpr.Italic.Val?.Value ?? true) ? FontStyles.Italic : FontStyles.Normal;
        if (ParseHalfPoints(rpr.FontSize?.Val?.Value) is { } size) run.FontSize = Units.PtToDip(size);
        if (rpr.Color?.Val?.Value is { } color && color != "auto" && TryColor(color, out var fg)) run.Foreground = new SolidColorBrush(fg);

        var decorations = new TextDecorationCollection();
        if (rpr.Underline?.Val is { } u && u.Value != W.UnderlineValues.None) decorations.Add(TextDecorations.Underline[0]);
        if (rpr.Strike is not null && (rpr.Strike.Val?.Value ?? true)) decorations.Add(TextDecorations.Strikethrough[0]);
        if (decorations.Count > 0) run.TextDecorations = decorations;

        if (rpr.Highlight?.Val?.Value is { } highlight && highlight != W.HighlightColorValues.None)
            run.Background = new SolidColorBrush(HighlightColor(highlight));
        else if (rpr.Shading?.Fill?.Value is { } fill && fill != "auto" && TryColor(fill, out var shade))
            run.Background = new SolidColorBrush(shade);

        var vert = rpr.VerticalTextAlignment?.Val?.Value;
        if (vert == W.VerticalPositionValues.Superscript) run.BaselineAlignment = BaselineAlignment.Superscript;
        else if (vert == W.VerticalPositionValues.Subscript) run.BaselineAlignment = BaselineAlignment.Subscript;
        if (run.BaselineAlignment != BaselineAlignment.Baseline && rpr.FontSize is null) run.FontSize = run.FontSize * 0.75;
    }

    private Inline? ReadDrawing(W.Drawing drawing)
    {
        var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
        var width = extent?.Cx?.Value is { } cx ? Units.EmuToDip(cx) : 200;
        var height = extent?.Cy?.Value is { } cy ? Units.EmuToDip(cy) : 150;
        var description = drawing.Descendants<DW.DocProperties>().FirstOrDefault()?.Description?.Value;

        if (ShapeData.TryDecode(description) is { } shape)
            return new InlineUIContainer(ShapeFactory.Create(shape with { Width = width, Height = height })) { BaselineAlignment = BaselineAlignment.Bottom };

        var embed = drawing.Descendants<A.Blip>().FirstOrDefault()?.Embed?.Value;
        return ImageFrom(embed, width, height);
    }

    private Inline? ImageFrom(string? relationship, double width, double height)
    {
        if (string.IsNullOrEmpty(relationship) || !_main.TryGetPartById(relationship, out var found) || found is not ImagePart part) return null;
        using var stream = part.GetStream();
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ImageFactory.CreateInline(ms.ToArray(), part.ContentType, width, height);
    }

    /// <summary>Imagen en el formato antiguo (VML): la usan los .docx convertidos de .doc y los objetos incrustados.</summary>
    private Inline? ReadVmlImage(OpenXmlElement holder)
    {
        var image = holder.Descendants().FirstOrDefault(e => e.LocalName == "imagedata");
        var id = image?.GetAttributes().FirstOrDefault(a => a.LocalName == "id").Value;
        var style = image?.Parent?.GetAttributes().FirstOrDefault(a => a.LocalName == "style").Value ?? "";
        double Size(string name, double fallback) =>
            System.Text.RegularExpressions.Regex.Match(style, $@"(?:^|;)\s*{name}:\s*([\d.]+)(pt|in|px|cm|mm)?") is { Success: true } m
            && double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)
                ? v * m.Groups[2].Value switch { "in" => 96, "cm" => 96 / 2.54, "mm" => 96 / 25.4, "px" => 1, _ => 96 / 72.0 } : fallback;
        return ImageFrom(id, Size("width", 200), Size("height", 150));
    }

    // ─────────────────────────────── Sección ───────────────────────────────

    private void ReadSection(W.SectionProperties sect)
    {
        var ps = _model.PageSetup;
        if (sect.GetFirstChild<W.PageSize>() is { } size && size.Width?.Value is { } w && size.Height?.Value is { } h)
        {
            var wd = Units.TwipsToDip(w);
            var hd = Units.TwipsToDip(h);
            ps.Paper = PageSetup.DetectPaper(wd, hd);
            ps.Orientation = size.Orient?.Value == W.PageOrientationValues.Landscape || wd > hd
                ? PageOrientation.Landscape : PageOrientation.Portrait;
        }
        if (sect.GetFirstChild<W.PageMargin>() is { } m)
        {
            if (m.Top?.Value is { } top) ps.MarginTop = Units.TwipsToDip(Math.Abs(top));
            if (m.Bottom?.Value is { } bottom) ps.MarginBottom = Units.TwipsToDip(Math.Abs(bottom));
            if (m.Left?.Value is { } left) ps.MarginLeft = Units.TwipsToDip(left);
            if (m.Right?.Value is { } right) ps.MarginRight = Units.TwipsToDip(right);
        }
        if (sect.GetFirstChild<W.Columns>() is { } cols)
        {
            ps.Columns = Math.Clamp((int)(cols.ColumnCount?.Value ?? 1), 1, 4);
            if (TwipsDip(cols.Space?.Value) is { } gap) ps.ColumnGap = gap;
        }

        var hf = _model.HeaderFooter;
        var headerRef = sect.Elements<W.HeaderReference>().FirstOrDefault(r => r.Type?.Value == W.HeaderFooterValues.Default)
                        ?? sect.Elements<W.HeaderReference>().FirstOrDefault();
        if (headerRef?.Id?.Value is { } hid && _main.GetPartById(hid) is HeaderPart hp && hp.Header is not null)
        {
            var (text, position) = ReadHeaderFooterText(hp.Header, isHeader: true);
            hf.HeaderText = text;
            if (position != PageNumberPosition.None) hf.PageNumbers = position;
        }

        var footerRef = sect.Elements<W.FooterReference>().FirstOrDefault(r => r.Type?.Value == W.HeaderFooterValues.Default)
                        ?? sect.Elements<W.FooterReference>().FirstOrDefault();
        if (footerRef?.Id?.Value is { } fid && _main.GetPartById(fid) is FooterPart fp && fp.Footer is not null)
        {
            var (text, position) = ReadHeaderFooterText(fp.Footer, isHeader: false);
            hf.FooterText = text;
            if (position != PageNumberPosition.None) hf.PageNumbers = position;
        }
    }

    /// <summary>Texto con campos {PAGE}/{NUMPAGES}. Un párrafo que sólo contiene el número de página se convierte en la opción de numeración.</summary>
    private static (string Text, PageNumberPosition Position) ReadHeaderFooterText(OpenXmlCompositeElement root, bool isHeader)
    {
        var lines = new List<string>();
        var position = PageNumberPosition.None;
        foreach (var p in root.Elements<W.Paragraph>())
        {
            var sb = new StringBuilder();
            var inCode = false;
            var pendingField = "";
            foreach (var node in p.Descendants())
            {
                switch (node)
                {
                    case W.SimpleField sf:
                        sb.Append(FieldPlaceholder(sf.Instruction?.Value));
                        break;
                    case W.FieldChar fc when fc.FieldCharType?.Value == W.FieldCharValues.Begin:
                        inCode = true;
                        pendingField = "";
                        break;
                    case W.FieldCode code when inCode:
                        pendingField += code.Text;
                        break;
                    case W.FieldChar fc when fc.FieldCharType?.Value == W.FieldCharValues.Separate:
                        sb.Append(FieldPlaceholder(pendingField));
                        inCode = false;
                        break;
                    case W.FieldChar fc when fc.FieldCharType?.Value == W.FieldCharValues.End:
                        inCode = false;
                        break;
                    case W.Text t when !inCode && t.Ancestors<W.SimpleField>().FirstOrDefault() is null && !InFieldResult(t):
                        sb.Append(t.Text);
                        break;
                    case W.TabChar:
                        sb.Append('\t');
                        break;
                }
            }
            var line = sb.ToString();
            var jc = p.ParagraphProperties?.Justification?.Val?.Value;
            if (line.Trim() == HeaderFooter.PageField && position == PageNumberPosition.None)
            {
                position = isHeader ? PageNumberPosition.HeaderRight
                    : jc == W.JustificationValues.Right ? PageNumberPosition.FooterRight : PageNumberPosition.FooterCenter;
                continue;
            }
            lines.Add(line);
        }
        while (lines.Count > 0 && lines[^1].Trim().Length == 0) lines.RemoveAt(lines.Count - 1);
        return (string.Join("\n", lines), position);
    }

    /// <summary>¿El texto es el resultado de un campo complejo (entre "separate" y "end")?</summary>
    private static bool InFieldResult(W.Text text)
    {
        var run = text.Ancestors<W.Run>().FirstOrDefault();
        if (run is null) return false;
        var depth = 0;
        foreach (var previous in run.ElementsBefore().OfType<W.Run>().Reverse())
        {
            var fc = previous.GetFirstChild<W.FieldChar>()?.FieldCharType?.Value;
            if (fc == W.FieldCharValues.End) depth--;
            else if (fc == W.FieldCharValues.Separate && depth == 0) return true;
            else if (fc == W.FieldCharValues.Begin) depth++;
            if (depth > 0) return false;
        }
        return false;
    }

    private static string FieldPlaceholder(string? instruction)
    {
        var name = instruction?.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault()?.ToUpperInvariant();
        return name switch
        {
            "PAGE" => HeaderFooter.PageField,
            "NUMPAGES" or "SECTIONPAGES" => HeaderFooter.NumPagesField,
            _ => "",
        };
    }

    // ─────────────────────────────── Utilidades ───────────────────────────────

    private static double? ParseHalfPoints(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var half) ? half / 2.0 : null;

    private static double? TwipsDip(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var twips) ? Units.TwipsToDip(twips) : null;

    private static double? TwipsPt(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var twips) ? twips / 20.0 : null;

    private static double? LineMultiplier(W.SpacingBetweenLines sp)
    {
        if (!double.TryParse(sp.Line?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var line)) return null;
        var rule = sp.LineRule?.Value;
        if (rule is null || rule == W.LineSpacingRuleValues.Auto) return Math.Clamp(line / 240.0, 0.5, 5);
        return Math.Clamp(line / 20.0 / 13.0, 0.5, 5); // exacto/mínimo en puntos → aproximación
    }

    private static bool TryColor(string hex, out Color color)
    {
        try
        {
            color = (Color)ColorConverter.ConvertFromString("#" + hex.TrimStart('#'));
            return true;
        }
        catch (FormatException)
        {
            color = Colors.Black;
            return false;
        }
    }

    private static Color HighlightColor(W.HighlightColorValues value)
    {
        if (value == W.HighlightColorValues.Yellow) return Colors.Yellow;
        if (value == W.HighlightColorValues.Green) return Color.FromRgb(0, 255, 0);
        if (value == W.HighlightColorValues.Cyan) return Colors.Cyan;
        if (value == W.HighlightColorValues.Magenta) return Colors.Magenta;
        if (value == W.HighlightColorValues.Blue) return Colors.Blue;
        if (value == W.HighlightColorValues.Red) return Colors.Red;
        if (value == W.HighlightColorValues.LightGray) return Color.FromRgb(211, 211, 211);
        if (value == W.HighlightColorValues.DarkYellow) return Color.FromRgb(128, 128, 0);
        return Colors.Yellow;
    }
}

/// <summary>Creación de imágenes en línea a partir de bytes.</summary>
public static class ImageFactory
{
    public static InlineUIContainer CreateInline(byte[] bytes, string contentType, double width, double height)
    {
        var image = new Image
        {
            Source = NovaOffice.UI.Imaging.ImageLoader.LoadOrPlaceholder(bytes, width, height),
            Width = width,
            Height = height,
            Stretch = Stretch.Fill,
            Tag = new ImageData(bytes, contentType),
        };
        return new InlineUIContainer(image) { BaselineAlignment = BaselineAlignment.Bottom };
    }

    public static BitmapImage Load(byte[] bytes)
    {
        var bitmap = new BitmapImage();
        using var ms = new MemoryStream(bytes);
        bitmap.BeginInit();
        bitmap.CacheOption = BitmapCacheOption.OnLoad;
        bitmap.StreamSource = ms;
        bitmap.EndInit();
        bitmap.Freeze();
        return bitmap;
    }

    public static string ContentTypeFor(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".jpg" or ".jpeg" => "image/jpeg",
        ".gif" => "image/gif",
        ".bmp" => "image/bmp",
        _ => "image/png",
    };
}
