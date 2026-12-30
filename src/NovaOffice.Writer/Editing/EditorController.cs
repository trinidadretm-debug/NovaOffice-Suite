using System.Diagnostics;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>Estado de formato en la posición del cursor, para reflejarlo en la cinta.</summary>
public sealed record SelectionState(
    string? FontFamily, double? FontSizePt, bool Bold, bool Italic, bool Underline, bool Strike,
    bool Superscript, bool Subscript, TextAlignment Alignment, string StyleId, double LineSpacing,
    bool InList, bool InTable, bool OnHyperlink, double SpaceBeforePt, double SpaceAfterPt);

public sealed record FindOptions(bool MatchCase, bool WholeWord);

public sealed record DocumentStatistics(int Words, int Characters, int CharactersNoSpaces, int Paragraphs, int Lines);

/// <summary>
/// Operaciones de edición sobre el RichTextBox de NovaWriter. Todo cambio se envuelve en
/// BeginChange/EndChange para que sea una sola unidad de deshacer.
/// </summary>
public sealed partial class EditorController
{
    public EditorController(RichTextBox rtb, WriterDocumentModel model, Func<string> author)
    {
        Rtb = rtb;
        Model = model;
        TrackChanges = new TrackChangesController(rtb, model, author);
        Comments = new CommentsController(rtb, model, author);
        rtb.PreviewMouseLeftButtonDown += OnPreviewMouseLeftButtonDown;
        rtb.PreviewTextInput += (_, e) =>
        {
            if (!TrackChanges.Enabled && !e.Handled && e.Text.Length > 0 && !char.IsControl(e.Text[0]) && FootnoteController.TypeBesideMarker(rtb, e.Text)) e.Handled = true;
        };
        rtb.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Space || e.Handled || TrackChanges.Enabled || (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Alt)) != 0) return;
            if (FootnoteController.TypeBesideMarker(rtb, " ")) e.Handled = true;
        };
    }

    public RichTextBox Rtb { get; }
    public WriterDocumentModel Model { get; }
    public TrackChangesController TrackChanges { get; }
    public CommentsController Comments { get; }

    /// <summary>Cambios fuera del texto (página, estilos, encabezado…) que también ensucian el documento.</summary>
    public event EventHandler? DocumentPropertiesChanged;

    private void RaisePropertiesChanged() => DocumentPropertiesChanged?.Invoke(this, EventArgs.Empty);

    private void Edit(Action action)
    {
        Rtb.BeginChange();
        try { action(); }
        finally { Rtb.EndChange(); }
        Rtb.Focus();
    }

    // ─────────────────────────────── Estado ───────────────────────────────

    public SelectionState GetSelectionState()
    {
        var sel = Rtb.Selection;
        string? family = sel.GetPropertyValue(TextElement.FontFamilyProperty) is FontFamily ff ? ff.Source : null;
        double? size = sel.GetPropertyValue(TextElement.FontSizeProperty) is double s ? Math.Round(Units.DipToPt(s) * 2) / 2 : null;
        var weight = sel.GetPropertyValue(TextElement.FontWeightProperty);
        var style = sel.GetPropertyValue(TextElement.FontStyleProperty);
        var decorations = sel.GetPropertyValue(Inline.TextDecorationsProperty) as TextDecorationCollection;
        var baseline = sel.GetPropertyValue(Inline.BaselineAlignmentProperty);
        var align = sel.GetPropertyValue(Block.TextAlignmentProperty) is TextAlignment a ? a : TextAlignment.Left;
        var paragraph = sel.Start.Paragraph;
        var styleId = paragraph is null ? StyleSet.NormalId : WriterProps.GetStyleId(paragraph);
        return new SelectionState(family, size,
            weight is FontWeight w && w.ToOpenTypeWeight() >= 600,
            style is FontStyle fs && fs == FontStyles.Italic,
            decorations?.Any(d => d.Location == TextDecorationLocation.Underline) == true,
            decorations?.Any(d => d.Location == TextDecorationLocation.Strikethrough) == true,
            baseline is BaselineAlignment.Superscript, baseline is BaselineAlignment.Subscript,
            align, styleId,
            paragraph is null ? 1.15 : Model.Styles.LineSpacingOf(paragraph),
            paragraph?.Parent is ListItem, FindAncestor<TableCell>(sel.Start) is not null,
            FindAncestor<Hyperlink>(sel.Start) is not null,
            paragraph is null ? 0 : Math.Round(Units.DipToPt(paragraph.Margin.Top)),
            paragraph is null ? 0 : Math.Round(Units.DipToPt(paragraph.Margin.Bottom)));
    }

    public static T? FindAncestor<T>(TextPointer pointer) where T : DependencyObject
    {
        for (DependencyObject? e = pointer.Parent; e is not null; e = LogicalTreeHelper.GetParent(e))
            if (e is T match) return match;
        return null;
    }

    public IReadOnlyList<Paragraph> SelectedParagraphs()
    {
        var sel = Rtb.Selection;
        var all = WriterDocumentModel.AllParagraphs(Model.Document.Blocks).ToList();
        var result = all.Where(p => p.ContentEnd.CompareTo(sel.Start) >= 0 && p.ContentStart.CompareTo(sel.End) <= 0).ToList();
        if (result.Count == 0 && sel.Start.Paragraph is { } current) result.Add(current);
        return result;
    }

    // ─────────────────────────────── Caracteres ───────────────────────────────

    private void ApplyCharacter(DependencyProperty property, object? value)
    {
        Edit(() =>
        {
            var sel = Rtb.Selection;
            if (sel.IsEmpty)
            {
                // Sin selección se aplica a la palabra bajo el cursor (como Word) o a lo que se escriba después.
                var word = WordAt(sel.Start);
                if (word is not null && !word.IsEmpty)
                {
                    word.ApplyPropertyValue(property, value);
                    return;
                }
            }
            sel.ApplyPropertyValue(property, value);
        });
    }

    public void SetFontFamily(string family) => ApplyCharacter(TextElement.FontFamilyProperty, new FontFamily(family));

    public void SetFontSize(double pt) => ApplyCharacter(TextElement.FontSizeProperty, Units.PtToDip(Math.Clamp(pt, 1, 1638)));

    public void GrowFont(bool grow)
    {
        var current = GetSelectionState().FontSizePt ?? Model.Styles.Normal.FontSizePt;
        var sizes = new[] { 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72 };
        var next = grow ? sizes.FirstOrDefault(s => s > current, current + 2) : sizes.LastOrDefault(s => s < current, Math.Max(1, current - 1));
        SetFontSize(next);
    }

    public void ToggleBold() => ApplyCharacter(TextElement.FontWeightProperty,
        GetSelectionState().Bold ? FontWeights.Normal : FontWeights.Bold);

    public void ToggleItalic() => ApplyCharacter(TextElement.FontStyleProperty,
        GetSelectionState().Italic ? FontStyles.Normal : FontStyles.Italic);

    public void ToggleUnderline() => ToggleDecoration(TextDecorationLocation.Underline);

    public void ToggleStrike() => ToggleDecoration(TextDecorationLocation.Strikethrough);

    private void ToggleDecoration(TextDecorationLocation location)
    {
        var state = GetSelectionState();
        var underline = state.Underline;
        var strike = state.Strike;
        if (location == TextDecorationLocation.Underline) underline = !underline;
        else strike = !strike;
        var collection = new TextDecorationCollection();
        if (underline) collection.Add(TextDecorations.Underline[0]);
        if (strike) collection.Add(TextDecorations.Strikethrough[0]);
        ApplyCharacter(Inline.TextDecorationsProperty, collection);
    }

    public void ToggleBaseline(BaselineAlignment target)
    {
        var current = Rtb.Selection.GetPropertyValue(Inline.BaselineAlignmentProperty);
        ApplyCharacter(Inline.BaselineAlignmentProperty, current is BaselineAlignment b && b == target ? BaselineAlignment.Baseline : target);
    }

    public void SetForeground(Color color) => ApplyCharacter(TextElement.ForegroundProperty, new SolidColorBrush(color));

    public void SetHighlight(Color? color) => ApplyCharacter(TextElement.BackgroundProperty,
        color is null ? null : new SolidColorBrush(color.Value));

    public void ClearFormatting() => Edit(() =>
    {
        Rtb.Selection.ClearAllProperties();
        foreach (var p in SelectedParagraphs())
            Model.Styles.Apply(p, WriterProps.GetStyleId(p), clearDirect: false);
    });

    /// <summary>Copiar formato: devuelve una función que lo aplica a la selección siguiente.</summary>
    public Action CaptureFormat()
    {
        var sel = Rtb.Selection;
        var props = new[] { TextElement.FontFamilyProperty, TextElement.FontSizeProperty, TextElement.FontWeightProperty,
            TextElement.FontStyleProperty, TextElement.ForegroundProperty, TextElement.BackgroundProperty, Inline.TextDecorationsProperty };
        var values = props.Select(p => (p, sel.GetPropertyValue(p))).Where(x => x.Item2 != DependencyProperty.UnsetValue).ToList();
        return () => Edit(() => { foreach (var (p, v) in values) Rtb.Selection.ApplyPropertyValue(p, v); });
    }

    public void ChangeCase(bool upper) => Edit(() =>
    {
        var sel = Rtb.Selection;
        if (sel.IsEmpty) return;
        var text = sel.Text;
        sel.Text = upper ? text.ToUpper() : text.ToLower();
    });

    private static TextRange? WordAt(TextPointer pointer)
    {
        if (pointer.Paragraph is null) return null;
        var map = ParagraphTextMap.Build(pointer.Paragraph);
        var offset = map.OffsetOf(pointer);
        if (offset < 0 || map.Text.Length == 0) return null;
        var start = offset;
        var end = offset;
        while (start > 0 && char.IsLetterOrDigit(map.Text[start - 1])) start--;
        while (end < map.Text.Length && char.IsLetterOrDigit(map.Text[end])) end++;
        // El cursor debe estar dentro de la palabra, no en un borde.
        if (start == end || offset == start || offset == end) return null;
        return map.Range(start, end - start);
    }

    // ─────────────────────────────── Párrafos ───────────────────────────────

    public void SetAlignment(TextAlignment alignment) => Edit(() =>
    {
        foreach (var p in SelectedParagraphs()) p.TextAlignment = alignment;
    });

    public void SetLineSpacing(double multiplier) => Edit(() =>
    {
        foreach (var p in SelectedParagraphs()) StyleSet.ApplyLineSpacing(p, multiplier);
    });

    public void SetParagraphSpacing(double? beforePt, double? afterPt) => Edit(() =>
    {
        foreach (var p in SelectedParagraphs())
        {
            var m = p.Margin;
            if (beforePt is not null) m.Top = Units.PtToDip(Math.Max(0, beforePt.Value));
            if (afterPt is not null) m.Bottom = Units.PtToDip(Math.Max(0, afterPt.Value));
            p.Margin = m;
        }
    });

    public void SetIndents(double? leftCm, double? rightCm, double? firstLineCm) => Edit(() =>
    {
        foreach (var p in SelectedParagraphs())
        {
            var m = p.Margin;
            if (leftCm is not null) m.Left = Units.CmToDip(Math.Max(0, leftCm.Value));
            if (rightCm is not null) m.Right = Units.CmToDip(Math.Max(0, rightCm.Value));
            p.Margin = m;
            if (firstLineCm is not null) p.TextIndent = Units.CmToDip(firstLineCm.Value);
        }
    });

    public void ChangeIndent(bool increase)
    {
        if (Rtb.Selection.Start.Paragraph?.Parent is ListItem)
        {
            (increase ? EditingCommands.IncreaseIndentation : EditingCommands.DecreaseIndentation).Execute(null, Rtb);
            return;
        }
        Edit(() =>
        {
            foreach (var p in SelectedParagraphs())
            {
                var m = p.Margin;
                m.Left = Math.Max(0, m.Left + (increase ? 36 : -36));
                p.Margin = m;
            }
        });
    }

    public void ToggleBullets() => EditingCommands.ToggleBullets.Execute(null, Rtb);

    public void ToggleNumbering() => EditingCommands.ToggleNumbering.Execute(null, Rtb);

    public void SetListMarker(TextMarkerStyle marker)
    {
        if (Rtb.Selection.Start.Paragraph?.Parent is not ListItem)
        {
            if (marker is TextMarkerStyle.Decimal or TextMarkerStyle.LowerLatin or TextMarkerStyle.UpperLatin
                or TextMarkerStyle.LowerRoman or TextMarkerStyle.UpperRoman) ToggleNumbering();
            else ToggleBullets();
        }
        Edit(() =>
        {
            if (Rtb.Selection.Start.Paragraph?.Parent is ListItem { Parent: List list }) list.MarkerStyle = marker;
        });
    }

    public void ApplyStyle(string styleId) => Edit(() =>
    {
        foreach (var p in SelectedParagraphs()) Model.Styles.Apply(p, styleId, clearDirect: true);
    });

    public void UpdateStyle(ParagraphStyleDef updated)
    {
        var index = Model.Styles.Styles.FindIndex(s => s.Id == updated.Id);
        if (index < 0) return;
        Model.Styles.Styles[index] = updated;
        Edit(Model.ReapplyStyles);
        RaisePropertiesChanged();
    }

    /// <summary>Crea/actualiza un estilo a partir del formato del párrafo actual ("Actualizar para que coincida").</summary>
    public ParagraphStyleDef StyleFromSelection(string styleId)
    {
        var def = Model.Styles.Get(styleId).Clone();
        var state = GetSelectionState();
        if (state.FontFamily is not null) def.FontFamily = state.FontFamily;
        if (state.FontSizePt is not null) def.FontSizePt = state.FontSizePt.Value;
        def.Bold = state.Bold;
        def.Italic = state.Italic;
        if (Rtb.Selection.GetPropertyValue(TextElement.ForegroundProperty) is SolidColorBrush b) def.Color = "#" + DocxWriter.Hex(b.Color);
        return def;
    }

    // ─────────────────────────────── Insertar ───────────────────────────────

    public void InsertPageBreak() => Edit(() =>
    {
        EditingCommands.EnterParagraphBreak.Execute(null, Rtb);
        if (Rtb.CaretPosition.Paragraph is { } p) p.BreakPageBefore = true;
    });

    public void InsertText(string text) => Edit(() =>
    {
        if (TrackChanges.Enabled) TrackChanges.InsertTracked(text);
        else
        {
            Rtb.Selection.Text = text;
            Rtb.Selection.Select(Rtb.Selection.End, Rtb.Selection.End);
        }
    });

    public void InsertImage(string path)
    {
        var bytes = File.ReadAllBytes(path);
        var bitmap = ImageFactory.Load(bytes);
        var maxWidth = Model.PageSetup.ContentWidth;
        var width = Math.Min(bitmap.Width, maxWidth);
        var height = bitmap.Height * (width / Math.Max(1, bitmap.Width));
        InsertInline(ImageFactory.CreateInline(bytes, ImageFactory.ContentTypeFor(path), width, height));
    }

    public void InsertShape(ShapeKind kind)
    {
        var (w, h) = kind == ShapeKind.Line ? (160.0, 40.0) : kind == ShapeKind.Arrow ? (140.0, 70.0) : (120.0, 90.0);
        var data = new ShapeData(kind, "#5B8DEF", "#2B579A", w, h);
        InsertInline(new InlineUIContainer(ShapeFactory.Create(data)) { BaselineAlignment = BaselineAlignment.Bottom });
    }

    private void InsertInline(Inline inline) => Edit(() =>
    {
        if (!Rtb.Selection.IsEmpty) Rtb.Selection.Text = "";
        var position = Rtb.CaretPosition.GetInsertionPosition(LogicalDirection.Forward);
        if (position.Paragraph is null)
        {
            var p = Model.NewParagraph(StyleSet.NormalId);
            Model.Document.Blocks.Add(p);
            position = p.ContentStart;
        }

        if (position.Parent is Run run && position.CompareTo(run.ContentStart) > 0 && position.CompareTo(run.ContentEnd) < 0)
        {
            var tail = new Run(new TextRange(position, run.ContentEnd).Text);
            new TextRange(position, run.ContentEnd).Text = "";
            InlinesOf(run).InsertAfter(run, inline);
            if (tail.Text.Length > 0) InlinesOf(run).InsertAfter(inline, tail);
        }
        else if (position.Parent is Run r2 && position.CompareTo(r2.ContentStart) == 0) InlinesOf(r2).InsertBefore(r2, inline);
        else if (position.Parent is Run r3) InlinesOf(r3).InsertAfter(r3, inline);
        else position.Paragraph!.Inlines.Add(inline);
        Rtb.Selection.Select(inline.ElementEnd, inline.ElementEnd);
    });

    private static InlineCollection InlinesOf(Inline inline) =>
        inline.Parent is Span span ? span.Inlines : ((Paragraph)inline.Parent).Inlines;

    public static Image? SelectedImage(RichTextBox rtb)
    {
        var sel = rtb.Selection;
        var element = sel.Start.GetAdjacentElement(LogicalDirection.Forward) as InlineUIContainer
                      ?? sel.End.GetAdjacentElement(LogicalDirection.Backward) as InlineUIContainer;
        return element?.Child as Image;
    }

    public void ResizeImage(Image image, double percent) => Edit(() =>
    {
        var w = (double.IsNaN(image.Width) ? image.ActualWidth : image.Width) * percent / 100;
        var h = (double.IsNaN(image.Height) ? image.ActualHeight : image.Height) * percent / 100;
        image.Width = Math.Clamp(w, 8, Model.PageSetup.ContentWidth);
        image.Height = h * (image.Width / Math.Max(1, w));
    });

    public void InsertHyperlink(string address, string text)
    {
        if (!Uri.TryCreate(address.Contains("://") || address.StartsWith("mailto:") ? address : "https://" + address,
                UriKind.Absolute, out var uri)) throw new FormatException("La dirección no es válida.");
        Edit(() =>
        {
            var sel = Rtb.Selection;
            if (!sel.IsEmpty && (string.IsNullOrEmpty(text) || text == sel.Text))
            {
                var link = new Hyperlink(sel.Start, sel.End) { NavigateUri = uri };
                Rtb.Selection.Select(link.ElementEnd, link.ElementEnd);
                return;
            }
            if (!sel.IsEmpty) sel.Text = "";
            var position = Rtb.CaretPosition.GetInsertionPosition(LogicalDirection.Forward);
            var run = new Run(string.IsNullOrEmpty(text) ? address : text, position);
            var hyperlink = new Hyperlink(run.ContentStart, run.ContentEnd) { NavigateUri = uri };
            Rtb.Selection.Select(hyperlink.ElementEnd, hyperlink.ElementEnd);
        });
    }

    public void RemoveHyperlink() => Edit(() =>
    {
        var link = FindAncestor<Hyperlink>(Rtb.Selection.Start);
        if (link is null) return;
        var inlines = link.Inlines.ToList();
        var parent = InlinesOf(link);
        foreach (var inline in inlines)
        {
            link.Inlines.Remove(inline);
            parent.InsertBefore(link, inline);
        }
        parent.Remove(link);
    });

    /// <summary>Ctrl+clic: abre hipervínculos (sólo web y correo) y salta desde la tabla de contenido.</summary>
    private void OnPreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        var pointer = Rtb.GetPositionFromPoint(e.GetPosition(Rtb), snapToText: true);
        if (pointer is null) return;

        if (FindAncestor<Hyperlink>(pointer)?.NavigateUri is { } uri && uri.Scheme is "http" or "https" or "mailto")
        {
            Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
            e.Handled = true;
            return;
        }

        if (TocBuilder.EntryAt(pointer) is { } entry)
        {
            var target = entry.Target ?? Model.Headings().FirstOrDefault(h => WriterDocumentModel.PlainText(h).Trim() == entry.Text);
            if (target is not null)
            {
                Rtb.Selection.Select(target.ContentStart, target.ContentStart);
                target.BringIntoView();
                e.Handled = true;
            }
        }
    }

    public Footnote InsertFootnote(bool endnote = false)
    {
        var footnote = FootnoteController.Insert(Rtb, Model, endnote);
        Rtb.Focus();
        return footnote;
    }

    // ─────────────────────────────── Citas, bibliografía y correspondencia ───────────────────────────────

    public void InsertMergeField(string name)
    {
        var field = new MergeField(name);
        FootnoteController.InsertRun(Rtb, Model, new Run(field.Display) { Tag = field, Background = new SolidColorBrush(Color.FromRgb(0xE3, 0xEC, 0xF8)) });
        Rtb.Focus();
    }

    public void InsertCitation(BibliographySource source)
    {
        FootnoteController.InsertRun(Rtb, Model, new Run(source.Citation) { Tag = new CitationReference(source.Key) });
        Rtb.Focus();
    }

    /// <summary>Cambia las fuentes y pone al día las citas y la bibliografía que ya hay en el documento.</summary>
    public void SetSources(IReadOnlyList<BibliographySource> sources)
    {
        Model.Sources.Clear();
        Model.Sources.AddRange(sources);
        Edit(() =>
        {
            foreach (var run in WriterDocumentModel.AllInlines(Model.Document.Blocks).OfType<Run>().Where(r => r.Tag is CitationReference).ToList())
                if (sources.FirstOrDefault(s => s.Key == ((CitationReference)run.Tag).SourceKey) is { } source && run.Text != source.Citation) run.Text = source.Citation;
            if (FindBibliography() is { } section) FillBibliography(section);
        });
        RaisePropertiesChanged();
    }

    /// <summary>Inserta la bibliografía al final del documento, o la actualiza si ya existe.</summary>
    public void InsertOrUpdateBibliography() => Edit(() =>
    {
        if (FindBibliography() is not { } section)
        {
            section = new Section();
            WriterProps.SetIsBibliography(section, true);
            Model.Document.Blocks.Add(section);
        }
        FillBibliography(section);
        section.BringIntoView();
    });

    private Section? FindBibliography() => Model.Document.Blocks.OfType<Section>().FirstOrDefault(WriterProps.GetIsBibliography);

    private void FillBibliography(Section section)
    {
        section.Blocks.Clear();
        section.Blocks.Add(Model.NewParagraph(StyleSet.Heading1Id, "Bibliografía"));
        foreach (var source in Model.Sources.OrderBy(s => s.People.Count > 0 ? s.People[0].Last : s.Title, StringComparer.CurrentCultureIgnoreCase).ThenBy(s => s.Year))
        {
            var (before, title, after) = source.Entry;
            var p = Model.NewParagraph(StyleSet.NormalId);
            p.Margin = new Thickness(Units.CmToDip(1.27), 0, 0, Units.PtToDip(6));
            p.TextIndent = -Units.CmToDip(1.27);
            if (before.Length > 0) p.Inlines.Add(new Run(before));
            p.Inlines.Add(new Run(title) { FontStyle = FontStyles.Italic });
            p.Inlines.Add(new Run(after));
            section.Blocks.Add(p);
        }
        if (Model.Sources.Count == 0) section.Blocks.Add(Model.NewParagraph(StyleSet.NormalId, "Aún no hay fuentes. Añádalas en Referencias › Fuentes."));
    }

    public void InsertDateTime(bool withTime) =>
        InsertText(withTime ? DateTime.Now.ToString("dddd, d 'de' MMMM 'de' yyyy, h:mm tt") : DateTime.Now.ToString("d 'de' MMMM 'de' yyyy"));

    // ─────────────────────────────── Tabla de contenido ───────────────────────────────

    public void InsertOrUpdateToc(IReadOnlyList<int>? pages)
    {
        var entries = TocBuilder.BuildEntries(Model, pages);
        Edit(() =>
        {
            var existing = TocBuilder.FindToc(Model);
            if (existing is not null)
            {
                TocBuilder.Fill(existing, Model, entries);
                return;
            }
            var section = TocBuilder.CreateSection(Model, entries);
            var current = Rtb.CaretPosition.Paragraph;
            var topBlock = TopLevelBlock(current);
            if (topBlock is null) Model.Document.Blocks.InsertBefore(Model.Document.Blocks.FirstBlock, section);
            else Model.Document.Blocks.InsertBefore(topBlock, section);
        });
    }

    private Block? TopLevelBlock(DependencyObject? element)
    {
        for (var e = element; e is not null; e = LogicalTreeHelper.GetParent(e))
            if (e is Block b && b.Parent == Model.Document) return b;
        return null;
    }

    // ─────────────────────────────── Tablas ───────────────────────────────

    public void InsertTable(int rows, int columns) => Edit(() =>
    {
        var table = new Table { CellSpacing = 0, BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5), Margin = new Thickness(0, 6, 0, 6) };
        var width = Model.PageSetup.ContentWidth / columns;
        for (var c = 0; c < columns; c++) table.Columns.Add(new TableColumn { Width = new GridLength(width) });
        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        for (var r = 0; r < rows; r++) group.Rows.Add(NewRow(columns));

        var anchor = TopLevelBlock(Rtb.CaretPosition.Paragraph);
        if (anchor is null) Model.Document.Blocks.Add(table);
        else Model.Document.Blocks.InsertAfter(anchor, table);
        if (table.NextBlock is null) Model.Document.Blocks.InsertAfter(table, Model.NewParagraph(StyleSet.NormalId));
        var first = (Paragraph)group.Rows[0].Cells[0].Blocks.FirstBlock;
        Rtb.Selection.Select(first.ContentStart, first.ContentStart);
    });

    private TableRow NewRow(int columns)
    {
        var row = new TableRow();
        for (var c = 0; c < columns; c++) row.Cells.Add(NewCell());
        return row;
    }

    private TableCell NewCell() => new(Model.NewParagraph(StyleSet.NormalId))
    {
        BorderBrush = Brushes.DarkGray, BorderThickness = new Thickness(0.5), Padding = new Thickness(5, 3, 5, 3),
    };

    private (Table Table, TableRow Row, TableCell Cell)? CurrentCell()
    {
        var cell = FindAncestor<TableCell>(Rtb.Selection.Start);
        if (cell?.Parent is not TableRow row || row.Parent is not TableRowGroup group || group.Parent is not Table table) return null;
        return (table, row, cell);
    }

    public bool InsertRow(bool below)
    {
        if (CurrentCell() is not var (table, row, _)) return false;
        Edit(() =>
        {
            var group = (TableRowGroup)row.Parent;
            var grid = new TableGrid(group);
            var index = group.Rows.IndexOf(row) + (below ? 1 : 0);
            // Las celdas combinadas que cruzan el punto de inserción se alargan; en el resto se crea una celda.
            var crossing = grid.Slots.Where(s => s.Row < index && s.Row + s.Rows > index).ToList();
            foreach (var slot in crossing) slot.Cell.RowSpan = slot.Rows + 1;
            var columns = Math.Max(grid.ColumnCount, table.Columns.Count);
            group.Rows.Insert(index, NewRow(Math.Max(0, columns - crossing.Sum(s => s.Columns))));
        });
        return true;
    }

    public bool InsertColumn(bool right)
    {
        if (CurrentCell() is not var (table, row, cell)) return false;
        Edit(() =>
        {
            var here = new TableGrid((TableRowGroup)row.Parent).Of(cell);
            var index = here.Column + (right ? here.Columns : 0);
            foreach (var group in table.RowGroups)
            {
                var grid = new TableGrid(group);
                foreach (var slot in grid.Slots.Where(s => s.Column < index && s.Column + s.Columns > index)) slot.Cell.ColumnSpan = slot.Columns + 1;
                for (var r = 0; r < group.Rows.Count; r++)
                    if (!grid.Slots.Any(s => r >= s.Row && r < s.Row + s.Rows && s.Column < index && s.Column + s.Columns > index))
                        group.Rows[r].Cells.Insert(grid.InsertIndex(r, index), NewCell());
            }
            table.Columns.Insert(Math.Min(index, table.Columns.Count), new TableColumn { Width = new GridLength(Model.PageSetup.ContentWidth / (table.Columns.Count + 1)) });
            RebalanceColumns(table);
        });
        return true;
    }

    public bool DeleteRow()
    {
        if (CurrentCell() is not var (table, row, _)) return false;
        Edit(() =>
        {
            var group = (TableRowGroup)row.Parent;
            var grid = new TableGrid(group);
            var index = group.Rows.IndexOf(row);
            foreach (var slot in grid.Slots.Where(s => s.Rows > 1 && s.Row <= index && s.Row + s.Rows > index).ToList())
            {
                slot.Cell.RowSpan = slot.Rows - 1;
                if (slot.Row != index || index + 1 >= group.Rows.Count) continue;
                // La celda combinada empezaba aquí: baja a la fila siguiente con su contenido.
                var next = grid.InsertIndex(index + 1, slot.Column);
                row.Cells.Remove(slot.Cell);
                group.Rows[index + 1].Cells.Insert(Math.Min(next, group.Rows[index + 1].Cells.Count), slot.Cell);
            }
            group.Rows.Remove(row);
            if (table.RowGroups.Sum(g => g.Rows.Count) == 0) RemoveBlock(table);
        });
        return true;
    }

    public bool DeleteColumn()
    {
        if (CurrentCell() is not var (table, row, cell)) return false;
        Edit(() =>
        {
            var index = new TableGrid((TableRowGroup)row.Parent).Of(cell).Column;
            foreach (var group in table.RowGroups)
                foreach (var slot in new TableGrid(group).Slots.Where(s => s.Column <= index && s.Column + s.Columns > index).ToList())
                    if (slot.Columns > 1) slot.Cell.ColumnSpan = slot.Columns - 1;
                    else ((TableRow)slot.Cell.Parent).Cells.Remove(slot.Cell);
            if (index < table.Columns.Count) table.Columns.RemoveAt(index);
            if (table.Columns.Count == 0 || table.RowGroups.SelectMany(g => g.Rows).All(r => r.Cells.Count == 0)) RemoveBlock(table);
            else RebalanceColumns(table);
        });
        return true;
    }

    public bool DeleteTable()
    {
        if (CurrentCell() is not var (table, _, _)) return false;
        Edit(() => RemoveBlock(table));
        return true;
    }

    private void RebalanceColumns(Table table)
    {
        var width = Model.PageSetup.ContentWidth / Math.Max(1, table.Columns.Count);
        foreach (var c in table.Columns) c.Width = new GridLength(width);
    }

    private static void RemoveBlock(Block block)
    {
        switch (block.Parent)
        {
            case FlowDocument d: d.Blocks.Remove(block); break;
            case Section s: s.Blocks.Remove(block); break;
            case ListItem li: li.Blocks.Remove(block); break;
            case TableCell tc: tc.Blocks.Remove(block); break;
        }
    }

    public void SetCellShading(Color? color)
    {
        if (CurrentCell() is not var (_, _, cell)) return;
        Edit(() => cell.Background = color is null ? null : new SolidColorBrush(color.Value));
    }

    // ─────────────────────────────── Página ───────────────────────────────

    public void SetPageSetup(PageSetup setup)
    {
        Model.PageSetup = setup;
        RaisePropertiesChanged();
    }

    public void SetHeaderFooter(HeaderFooter hf)
    {
        Model.HeaderFooter = hf;
        RaisePropertiesChanged();
    }

    // ─────────────────────────────── Buscar y reemplazar ───────────────────────────────

    private static IEnumerable<(int Index, int Length)> Matches(string text, string query, FindOptions options)
    {
        if (query.Length == 0) yield break;
        var comparison = options.MatchCase ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase;
        var index = 0;
        while ((index = text.IndexOf(query, index, comparison)) >= 0)
        {
            var isWord = !options.WholeWord
                         || ((index == 0 || !char.IsLetterOrDigit(text[index - 1]))
                             && (index + query.Length == text.Length || !char.IsLetterOrDigit(text[index + query.Length])));
            if (isWord) yield return (index, query.Length);
            index += Math.Max(1, query.Length);
        }
    }

    /// <summary>Busca desde la selección actual y da la vuelta al documento. Devuelve false si no hay coincidencias.</summary>
    public bool FindNext(string query, FindOptions options, bool forward = true)
    {
        var paragraphs = WriterDocumentModel.AllParagraphs(Model.Document.Blocks).ToList();
        if (paragraphs.Count == 0 || query.Length == 0) return false;
        var origin = forward ? Rtb.Selection.End : Rtb.Selection.Start;

        var hits = new List<TextRange>();
        foreach (var p in paragraphs)
        {
            var map = ParagraphTextMap.Build(p);
            hits.AddRange(Matches(map.Text, query, options).Select(m => map.Range(m.Index, m.Length)));
        }
        if (hits.Count == 0) return false;

        var target = forward
            ? hits.FirstOrDefault(h => h.Start.CompareTo(origin) >= 0) ?? hits[0]
            : hits.LastOrDefault(h => h.End.CompareTo(origin) <= 0) ?? hits[^1];
        Rtb.Selection.Select(target.Start, target.End);
        (target.Start.Paragraph as FrameworkContentElement)?.BringIntoView();
        return true;
    }

    public int CountMatches(string query, FindOptions options) =>
        WriterDocumentModel.AllParagraphs(Model.Document.Blocks).Sum(p => Matches(ParagraphTextMap.Build(p).Text, query, options).Count());

    public bool ReplaceCurrent(string query, string replacement, FindOptions options)
    {
        var sel = Rtb.Selection;
        var comparison = options.MatchCase ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase;
        if (!sel.IsEmpty && string.Equals(sel.Text, query, comparison))
            Edit(() =>
            {
                if (TrackChanges.Enabled) TrackChanges.InsertTracked(replacement);
                else
                {
                    sel.Text = replacement;
                    Rtb.Selection.Select(sel.End, sel.End);
                }
            });
        return FindNext(query, options);
    }

    /// <summary>Reemplaza todas las coincidencias en una sola operación de deshacer.</summary>
    public int ReplaceAll(string query, string replacement, FindOptions options)
    {
        var count = 0;
        Edit(() =>
        {
            foreach (var p in WriterDocumentModel.AllParagraphs(Model.Document.Blocks).ToList())
            {
                var map = ParagraphTextMap.Build(p);
                var ranges = Matches(map.Text, query, options).Select(m => map.Range(m.Index, m.Length)).ToList();
                for (var i = ranges.Count - 1; i >= 0; i--)
                {
                    if (TrackChanges.Enabled)
                    {
                        Rtb.Selection.Select(ranges[i].Start, ranges[i].End);
                        TrackChanges.InsertTracked(replacement);
                    }
                    else ranges[i].Text = replacement;
                    count++;
                }
            }
        });
        return count;
    }

    // ─────────────────────────────── Estadísticas ───────────────────────────────

    public DocumentStatistics Statistics(bool selectionOnly = false)
    {
        string text;
        int paragraphs;
        if (selectionOnly && !Rtb.Selection.IsEmpty)
        {
            text = Rtb.Selection.Text;
            paragraphs = text.Split('\n').Count(l => l.Trim().Length > 0);
        }
        else
        {
            var maps = WriterDocumentModel.AllParagraphs(Model.Document.Blocks)
                .Where(p => !WriterDocumentModel.IsInsideToc(p))
                .Select(p => ParagraphTextMap.Build(p, skipDeletedChanges: true).Text.Replace("￼", "")).ToList();
            text = string.Join("\n", maps);
            paragraphs = maps.Count(m => m.Trim().Length > 0);
        }
        var words = WordRegex().Matches(text).Count;
        var chars = text.Count(c => c != '\n' && c != '\r');
        var noSpaces = text.Count(c => !char.IsWhiteSpace(c));
        var lines = Math.Max(paragraphs, (int)Math.Ceiling(chars / 90.0));
        return new DocumentStatistics(words, chars, noSpaces, paragraphs, lines);
    }

    [GeneratedRegex(@"[\p{L}\p{N}][\p{L}\p{N}'’\-]*")]
    private static partial Regex WordRegex();
}
